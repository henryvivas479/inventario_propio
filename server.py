import http.server
import json
import os
import sqlite3
import urllib.parse
import re
import base64
import socket
from datetime import datetime

PORT = 8000
DB_FILE = "negocio.db"
UPLOAD_DIR = os.path.join("uploads", "invoices")

# Ensure required directories exist
os.makedirs("public", exist_ok=True)
os.makedirs(UPLOAD_DIR, exist_ok=True)

def get_local_ip():
    """Detect the local network IP address automatically."""
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.settimeout(0.1)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        return "127.0.0.1"

LOCAL_IP = get_local_ip()

def get_startup_path():
    appdata = os.getenv('APPDATA')
    if appdata:
        return os.path.join(appdata, r"Microsoft\Windows\Start Menu\Programs\Startup")
    return None

def toggle_autostart(enable):
    startup_dir = get_startup_path()
    if not startup_dir:
        return False
    
    shortcut_path = os.path.join(startup_dir, "PulperiaReyDeReyes.lnk")
    if not enable:
        if os.path.exists(shortcut_path):
            try:
                os.remove(shortcut_path)
            except Exception:
                pass
        return True
    
    current_dir = os.path.abspath(os.path.dirname(__file__))
    target_path = os.path.join(current_dir, "run_app.vbs")
    
    if not os.path.exists(target_path):
        try:
            with open(target_path, "w") as f:
                f.write('Set WshShell = CreateObject("WScript.Shell")\n')
                f.write('WshShell.Run "pythonw.exe server.py", 0, false\n')
                f.write('WScript.Sleep 1000\n')
                f.write('WshShell.Run "cmd.exe /c start http://localhost:8000", 0, false\n')
        except Exception:
            pass
            
    vbs_script_path = os.path.join(current_dir, "temp_create_shortcut.vbs")
    vbs_content = f"""
Set WshShell = WScript.CreateObject("WScript.Shell")
Set oShellLink = WshShell.CreateShortcut("{shortcut_path.replace('\\\\', '\\\\\\\\').replace('"', '\\"')}")
oShellLink.TargetPath = "{target_path.replace('\\\\', '\\\\\\\\').replace('"', '\\"')}"
oShellLink.WorkingDirectory = "{current_dir.replace('\\\\', '\\\\\\\\').replace('"', '\\"')}"
oShellLink.WindowStyle = 1
oShellLink.Save
"""
    try:
        with open(vbs_script_path, "w", encoding="utf-8") as f:
            f.write(vbs_content)
        os.system(f'cscript //nologo "{vbs_script_path}"')
        if os.path.exists(vbs_script_path):
            os.remove(vbs_script_path)
        return True
    except Exception as e:
        print(f"Error creating startup shortcut: {e}")
        return False

def create_desktop_shortcut():
    try:
        user_profile = os.getenv('USERPROFILE')
        if not user_profile:
            return
        desktop_dir = os.path.join(user_profile, "Desktop")
        if not os.path.exists(desktop_dir):
            return
        
        shortcut_path = os.path.join(desktop_dir, "Pulperia Rey de Reyes.lnk")
        if os.path.exists(shortcut_path):
            return
            
        current_dir = os.path.abspath(os.path.dirname(__file__))
        target_path = os.path.join(current_dir, "run_app.vbs")
        
        if not os.path.exists(target_path):
            with open(target_path, "w") as f:
                f.write('Set WshShell = CreateObject("WScript.Shell")\n')
                f.write('WshShell.Run "pythonw.exe server.py", 0, false\n')
                f.write('WScript.Sleep 1000\n')
                f.write('WshShell.Run "cmd.exe /c start http://localhost:8000", 0, false\n')
                
        vbs_script_path = os.path.join(current_dir, "temp_create_shortcut_desktop.vbs")
        vbs_content = f"""
Set WshShell = WScript.CreateObject("WScript.Shell")
Set oShellLink = WshShell.CreateShortcut("{shortcut_path.replace('\\\\', '\\\\\\\\').replace('"', '\\"')}")
oShellLink.TargetPath = "{target_path.replace('\\\\', '\\\\\\\\').replace('"', '\\"')}"
oShellLink.WorkingDirectory = "{current_dir.replace('\\\\', '\\\\\\\\').replace('"', '\\"')}"
oShellLink.WindowStyle = 1
oShellLink.Save
"""
        with open(vbs_script_path, "w", encoding="utf-8") as f:
            f.write(vbs_content)
        os.system(f'cscript //nologo "{vbs_script_path}"')
        if os.path.exists(vbs_script_path):
            os.remove(vbs_script_path)
    except Exception as e:
        print(f"Error creating desktop shortcut: {e}")

def init_db():
    conn = sqlite3.connect(DB_FILE)
    # Enable WAL mode for concurrent multi-device access (read/write at same time)
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA synchronous=NORMAL")
    cursor = conn.cursor()
    
    # 1. Products table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS products (
        id TEXT PRIMARY KEY,
        name TEXT NOT NULL,
        category TEXT NOT NULL,
        stock REAL NOT NULL DEFAULT 0,
        cost_price REAL NOT NULL DEFAULT 0,
        sale_price REAL NOT NULL DEFAULT 0,
        expiration_date TEXT,
        supplier_id INTEGER,
        min_stock REAL NOT NULL DEFAULT 0,
        is_active INTEGER DEFAULT 1
    )
    """)
    
    # 2. Inventory log table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS inventory_log (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        product_id TEXT NOT NULL,
        type TEXT NOT NULL, -- 'ENTRADA_COMPRA', 'ENTRADA_AJUSTE', 'SALIDA_VENTA', 'SALIDA_PERDIDA', 'SALIDA_CASA', 'SALIDA_AJUSTE'
        quantity REAL NOT NULL,
        reason TEXT,
        date TEXT NOT NULL,
        FOREIGN KEY(product_id) REFERENCES products(id)
    )
    """)
    
    # 3. Sales table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS sales (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        date TEXT NOT NULL,
        total_amount REAL NOT NULL,
        total_cost REAL NOT NULL,
        payment_method TEXT NOT NULL, -- 'EFECTIVO', 'TARJETA', 'CREDITO'
        customer_name TEXT,
        customer_debt_id INTEGER,
        client_sale_id TEXT
    )
    """)
    try:
        cursor.execute("ALTER TABLE sales ADD COLUMN client_sale_id TEXT")
    except Exception:
        pass
    
    # 4. Sale items table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS sale_items (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        sale_id INTEGER NOT NULL,
        product_id TEXT NOT NULL,
        quantity REAL NOT NULL,
        unit_cost REAL NOT NULL,
        unit_price REAL NOT NULL,
        FOREIGN KEY(sale_id) REFERENCES sales(id) ON DELETE CASCADE,
        FOREIGN KEY(product_id) REFERENCES products(id)
    )
    """)
    
    # 5. Expenses table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS expenses (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        date TEXT NOT NULL,
        description TEXT NOT NULL,
        amount REAL NOT NULL,
        type TEXT NOT NULL -- 'NEGOCIO', 'PERSONAL'
    )
    """)
    
    # 6. Suppliers table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS suppliers (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        contact TEXT,
        phone TEXT,
        is_active INTEGER DEFAULT 1
    )
    """)
    
    # 7. Orders table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS orders (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        date TEXT NOT NULL,
        supplier_id INTEGER NOT NULL,
        status TEXT NOT NULL, -- 'PENDIENTE', 'RECIBIDO', 'CANCELADO'
        total_cost REAL NOT NULL,
        FOREIGN KEY(supplier_id) REFERENCES suppliers(id)
    )
    """)
    
    # 8. Order items table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS order_items (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        order_id INTEGER NOT NULL,
        product_id TEXT NOT NULL,
        quantity REAL NOT NULL,
        unit_cost REAL NOT NULL,
        FOREIGN KEY(order_id) REFERENCES orders(id) ON DELETE CASCADE
    )
    """)
    
    # 9. Debts table (customers credit accounts)
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS debts (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        customer_name TEXT NOT NULL,
        customer_phone TEXT,
        total_debt REAL NOT NULL DEFAULT 0,
        limit_amount REAL NOT NULL DEFAULT 999999,
        status TEXT NOT NULL DEFAULT 'ACTIVO'
    )
    """)
    # Safe migration: add 'status' column if it doesn't exist yet (for existing DBs)
    try:
        cursor.execute("ALTER TABLE debts ADD COLUMN status TEXT NOT NULL DEFAULT 'ACTIVO'")
    except Exception:
        pass  # Column already exists, ignore
    
    # 10. Debt transaction log table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS debt_log (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        debt_id INTEGER NOT NULL,
        date TEXT NOT NULL,
        type TEXT NOT NULL, -- 'CARGO', 'ABONO'
        amount REAL NOT NULL,
        sale_id INTEGER,
        reference TEXT,
        FOREIGN KEY(debt_id) REFERENCES debts(id)
    )
    """)
    
    # 11. Invoices table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS invoices (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        supplier_id INTEGER,
        invoice_number TEXT NOT NULL,
        date TEXT NOT NULL,
        total_amount REAL NOT NULL,
        status TEXT NOT NULL, -- 'PAGADA', 'PENDIENTE'
        file_path TEXT,
        comments TEXT,
        FOREIGN KEY(supplier_id) REFERENCES suppliers(id)
    )
    """)
    
    # 12. Supplier payments table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS supplier_payments (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        supplier_id INTEGER NOT NULL,
        invoice_id INTEGER,
        date TEXT NOT NULL,
        amount REAL NOT NULL,
        payment_method TEXT NOT NULL,
        FOREIGN KEY(supplier_id) REFERENCES suppliers(id)
    )
    """)

    # 13. Settings table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS settings (
        key TEXT PRIMARY KEY,
        value TEXT
    )
    """)
    # Seed default settings if empty
    cursor.execute("SELECT COUNT(*) FROM settings")
    if cursor.fetchone()[0] == 0:
        default_settings = [
            ("store_name", "Pulpería Rey de Reyes"),
            ("store_logo", ""),
            ("store_address", "Managua, Nicaragua"),
            ("store_phone", "+505 8888-8888"),
            ("store_owner", "Juan Pérez"),
            ("store_currency", "C$"),
            ("system_password", "admin")
        ]
        cursor.executemany("INSERT INTO settings (key, value) VALUES (?, ?)", default_settings)
    
    # Check if database is empty to seed initial sample data
    cursor.execute("SELECT COUNT(*) FROM products")
    if cursor.fetchone()[0] == 0:
        seed_data(cursor)
        
    # Indexes for performance optimization on large datasets (30,000+ products)
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_products_name ON products(name)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_products_category ON products(category)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_products_is_active ON products(is_active)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_inventory_log_product_id ON inventory_log(product_id)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_sale_items_sale_id ON sale_items(sale_id)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_sale_items_product_id ON sale_items(product_id)")
    
    conn.commit()
    conn.close()

def seed_data(cursor):
    # Seed suppliers
    suppliers = [
        ("Distribuidora El Clavo (Ferretería)", "Ing. Carlos Mendoza", "+505 8888-1111"),
        ("Distribuidora La Milagrosa (Abarrotes)", "Lic. Marta Gómez", "+505 8888-2222"),
        ("Farmacéutica del Sur", "Dr. Luis Altamirano", "+505 8888-3333"),
        ("Librería Universal", "Diana Castellón", "+505 8888-4444")
    ]
    for name, contact, phone in suppliers:
        cursor.execute("INSERT INTO suppliers (name, contact, phone, is_active) VALUES (?, ?, ?, 1)", (name, contact, phone))
        
    # Seed products
    products = [
        # Ferretería
        ("741001", "Martillo de Uña 16oz Stanley", "Ferretería", 15, 120.0, 180.0, None, 1, 3),
        ("741002", "Cinta Métrica 5m Stanley", "Ferretería", 20, 80.0, 120.0, None, 1, 4),
        ("741003", "Destornillador Phillips 1/4x4", "Ferretería", 25, 45.0, 70.0, None, 1, 5),
        # Abarrotes
        ("742001", "Arroz Faisán 1 Lb", "Abarrotes", 150, 14.0, 18.0, None, 2, 20),
        ("742002", "Aceite Vegetal Ideal 1L", "Abarrotes", 60, 48.0, 60.0, None, 2, 10),
        ("742003", "Leche Entera Anchor 1L", "Abarrotes", 40, 28.0, 35.0, "2026-09-15", 2, 8),
        ("742004", "Frijol Rojo Nacional 1 Lb", "Abarrotes", 120, 22.0, 28.0, None, 2, 15),
        # Farmacia
        ("743001", "Paracetamol 500mg (Caja 100 tab)", "Farmacia", 12, 60.0, 100.0, "2027-04-30", 3, 2),
        ("743002", "Ibuprofeno 400mg (Caja 100 tab)", "Farmacia", 10, 80.0, 130.0, "2027-02-28", 3, 2),
        ("743003", "Alcohol Antiséptico 70% 500ml", "Farmacia", 35, 30.0, 45.0, "2028-01-01", 3, 5),
        # Librería
        ("744001", "Cuaderno Universitario Loro 100hj", "Librería", 80, 22.0, 35.0, None, 4, 15),
        ("744002", "Bolígrafo Bic Cristal Azul (Caja 50)", "Librería", 8, 120.0, 180.0, None, 4, 2),
        ("744003", "Caja de Colores Prismacolor 12 u.", "Librería", 15, 65.0, 95.0, None, 4, 3)
    ]
    for pid, name, cat, stock, cost, sale, exp, sup_id, min_stk in products:
        cursor.execute("""
        INSERT INTO products (id, name, category, stock, cost_price, sale_price, expiration_date, supplier_id, min_stock, is_active)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 1)
        """, (pid, name, cat, stock, cost, sale, exp, sup_id, min_stk))
        
        # Log initial stock inputs
        cursor.execute("""
        INSERT INTO inventory_log (product_id, type, quantity, reason, date)
        VALUES (?, 'ENTRADA_AJUSTE', ?, 'Inventario inicial', ?)
        """, (pid, stock, datetime.now().strftime("%Y-%m-%d %H:%M:%S")))

    # Seed some debts/customers
    debts = [
        ("Juan Pérez", "+505 7777-1234", 150.0, 1500.0),
        ("Doña María López", "+505 5555-5678", 0.0, 1000.0)
    ]
    for name, phone, balance, lim in debts:
        cursor.execute("INSERT INTO debts (customer_name, customer_phone, total_debt, limit_amount) VALUES (?, ?, ?, ?)", (name, phone, balance, lim))
        if balance > 0:
            cursor.execute("""
            INSERT INTO debt_log (debt_id, date, type, amount, reference)
            VALUES (1, ?, 'CARGO', ?, 'Saldo inicial pendiente')
            """, (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), balance))

    # Seed a few basic business expenses
    expenses = [
        ("2026-06-05", "Pago de Energía Eléctrica Local", 450.0, "NEGOCIO"),
        ("2026-06-06", "Almuerzo familiar del fin de semana", 250.0, "PERSONAL")
    ]
    for dt, desc, amt, typ in expenses:
        cursor.execute("INSERT INTO expenses (date, description, amount, type) VALUES (?, ?, ?, ?)", (dt, desc, amt, typ))


class DatabaseConnection:
    def __enter__(self):
        self.conn = sqlite3.connect(DB_FILE, timeout=30, check_same_thread=False)
        self.conn.execute("PRAGMA journal_mode=WAL")
        self.conn.execute("PRAGMA synchronous=NORMAL")
        self.conn.row_factory = sqlite3.Row
        return self.conn
        
    def __exit__(self, exc_type, exc_val, exc_tb):
        self.conn.close()


class CustomRequestHandler(http.server.BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        # Suppress default verbose logging
        pass

    def send_json(self, data, status_code=200):
        self.send_response(status_code)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'GET, POST, PUT, DELETE, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type')
        self.end_headers()
        self.wfile.write(json.dumps(data, ensure_ascii=False).encode('utf-8'))

    def do_OPTIONS(self):
        self.send_response(200)
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'GET, POST, PUT, DELETE, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type')
        self.end_headers()

    def do_GET(self):
        url_parsed = urllib.parse.urlparse(self.path)
        path = url_parsed.path
        query = urllib.parse.parse_qs(url_parsed.query)

        # API Routes
        if path.startswith("/api/"):
            try:
                self.handle_api_get(path, query)
            except Exception as e:
                import traceback
                traceback.print_exc()
                self.send_json({"error": str(e)}, 500)
            return

        # Serve static files
        if path == "/":
            path = "/index.html"
            
        file_path = "public" + path
        # Fallback for uploaded files
        if path.startswith("/uploads/"):
            file_path = path.lstrip("/")
            
        if os.path.exists(file_path) and not os.path.isdir(file_path):
            self.serve_static_file(file_path)
        else:
            self.send_response(404)
            self.end_headers()
            self.wfile.write(b"Archivo no encontrado")

    def serve_static_file(self, file_path):
        content_type = 'text/plain'
        if file_path.endswith('.html'):
            content_type = 'text/html; charset=utf-8'
        elif file_path.endswith('.css'):
            content_type = 'text/css'
        elif file_path.endswith('.js'):
            content_type = 'application/javascript'
        elif file_path.endswith('.json'):
            content_type = 'application/json'
        elif file_path.endswith('.png'):
            content_type = 'image/png'
        elif file_path.endswith('.jpg') or file_path.endswith('.jpeg'):
            content_type = 'image/jpeg'
        elif file_path.endswith('.pdf'):
            content_type = 'application/pdf'
        elif file_path.endswith('.svg'):
            content_type = 'image/svg+xml'

        try:
            with open(file_path, 'rb') as f:
                content = f.read()
            self.send_response(200)
            self.send_header('Content-Type', content_type)
            self.send_header('Content-Length', str(len(content)))
            self.end_headers()
            self.wfile.write(content)
        except Exception as e:
            self.send_response(500)
            self.end_headers()
            self.wfile.write(f"Error sirviendo el archivo: {e}".encode())

    def handle_api_get(self, path, query):
        with DatabaseConnection() as conn:
            cursor = conn.cursor()

            # Server info (IP, name, version)
            if path == "/api/server-info":
                cursor.execute("SELECT value FROM settings WHERE key = 'store_name'")
                row = cursor.fetchone()
                store_name = row[0] if row else "Negocio"
                self.send_json({
                    "local_ip": LOCAL_IP,
                    "port": PORT,
                    "url_local": f"http://{LOCAL_IP}:{PORT}",
                    "url_caja": f"http://{LOCAL_IP}:{PORT}/caja.html",
                    "store_name": store_name,
                    "version": "2.0"
                })

            # Smart product search (by name or barcode/id)
            elif path == "/api/products/search":
                q = query.get("q", [""])[0].strip()
                limit = int(query.get("limit", ["10"])[0])
                if not q:
                    self.send_json([])
                    return
                cursor.execute("""
                    SELECT id, name, category, stock, sale_price, cost_price, min_stock
                    FROM products
                    WHERE is_active = 1 AND (
                        id = ? OR
                        id LIKE ? OR
                        name LIKE ? OR
                        category LIKE ?
                    )
                    ORDER BY
                        CASE WHEN id = ? THEN 0
                             WHEN id LIKE ? THEN 1
                             WHEN name LIKE ? THEN 2
                             ELSE 3 END,
                        name ASC
                    LIMIT ?
                """, (q, f"{q}%", f"%{q}%", f"%{q}%", q, f"{q}%", f"{q}%", limit))
                self.send_json([dict(row) for row in cursor.fetchall()])

            # Dashboard summary API
            elif path == "/api/dashboard-summary":
                # Sales summaries
                cursor.execute("""
                    SELECT 
                        SUM(CASE WHEN date(date) = date('now', 'localtime') THEN total_amount ELSE 0 END) as sales_today,
                        SUM(CASE WHEN date(date) = date('now', 'localtime') THEN total_cost ELSE 0 END) as cost_today,
                        SUM(CASE WHEN strftime('%Y-%W', date) = strftime('%Y-%W', 'now', 'localtime') THEN total_amount ELSE 0 END) as sales_week,
                        SUM(CASE WHEN strftime('%Y-%W', date) = strftime('%Y-%W', 'now', 'localtime') THEN total_cost ELSE 0 END) as cost_week,
                        SUM(CASE WHEN strftime('%Y-%m', date) = strftime('%Y-%m', 'now', 'localtime') THEN total_amount ELSE 0 END) as sales_month,
                        SUM(CASE WHEN strftime('%Y-%m', date) = strftime('%Y-%m', 'now', 'localtime') THEN total_cost ELSE 0 END) as cost_month,
                        SUM(CASE WHEN strftime('%Y', date) = strftime('%Y', 'now', 'localtime') THEN total_amount ELSE 0 END) as sales_year,
                        SUM(CASE WHEN strftime('%Y', date) = strftime('%Y', 'now', 'localtime') THEN total_cost ELSE 0 END) as cost_year
                    FROM sales
                """)
                sales_row = cursor.fetchone()
                
                # Business expenses summaries (month)
                cursor.execute("""
                    SELECT 
                        SUM(CASE WHEN type = 'NEGOCIO' AND strftime('%Y-%m', date) = strftime('%Y-%m', 'now', 'localtime') THEN amount ELSE 0 END) as exp_negocio_month,
                        SUM(CASE WHEN type = 'PERSONAL' AND strftime('%Y-%m', date) = strftime('%Y-%m', 'now', 'localtime') THEN amount ELSE 0 END) as exp_personal_month,
                        SUM(CASE WHEN type = 'NEGOCIO' THEN amount ELSE 0 END) as exp_negocio_total,
                        SUM(CASE WHEN type = 'PERSONAL' THEN amount ELSE 0 END) as exp_personal_total
                    FROM expenses
                """)
                expenses_row = cursor.fetchone()
                
                # Debts summary
                cursor.execute("SELECT COUNT(*), SUM(total_debt) FROM debts WHERE total_debt > 0")
                debts_row = cursor.fetchone()
                
                # Low stock summary
                cursor.execute("SELECT COUNT(*) FROM products WHERE stock <= min_stock AND is_active = 1")
                low_stock_count = cursor.fetchone()[0]
                
                # Expired products summary
                cursor.execute("SELECT COUNT(*) FROM products WHERE expiration_date IS NOT NULL AND expiration_date <= date('now', 'localtime') AND is_active = 1")
                expired_count = cursor.fetchone()[0]

                # Losses total (cost of expired/lost products)
                cursor.execute("""
                    SELECT SUM(l.quantity * p.cost_price) 
                    FROM inventory_log l 
                    JOIN products p ON l.product_id = p.id 
                    WHERE l.type = 'SALIDA_PERDIDA'
                """)
                losses_total = cursor.fetchone()[0] or 0.0

                # Household consumption total (at cost)
                cursor.execute("""
                    SELECT SUM(l.quantity * p.cost_price) 
                    FROM inventory_log l 
                    JOIN products p ON l.product_id = p.id 
                    WHERE l.type = 'SALIDA_CASA'
                """)
                household_total = cursor.fetchone()[0] or 0.0

                summary = {
                    "sales": {
                        "today": sales_row["sales_today"] or 0.0,
                        "today_cost": sales_row["cost_today"] or 0.0,
                        "week": sales_row["sales_week"] or 0.0,
                        "week_cost": sales_row["cost_week"] or 0.0,
                        "month": sales_row["sales_month"] or 0.0,
                        "month_cost": sales_row["cost_month"] or 0.0,
                        "year": sales_row["sales_year"] or 0.0,
                        "year_cost": sales_row["cost_year"] or 0.0,
                    },
                    "expenses": {
                        "business_month": expenses_row["exp_negocio_month"] or 0.0,
                        "personal_month": expenses_row["exp_personal_month"] or 0.0,
                        "business_total": expenses_row["exp_negocio_total"] or 0.0,
                        "personal_total": expenses_row["exp_personal_total"] or 0.0,
                    },
                    "debts": {
                        "count": debts_row[0] or 0,
                        "total": debts_row[1] or 0.0
                    },
                    "low_stock": low_stock_count,
                    "expired": expired_count,
                    "losses_total": losses_total,
                    "household_total": household_total
                }
                
                # Fetch recent sales for chart (last 30 days)
                cursor.execute("""
                    SELECT date(date) as day, SUM(total_amount) as amount, SUM(total_amount - total_cost) as profit
                    FROM sales 
                    WHERE date >= date('now', '-30 days', 'localtime')
                    GROUP BY day
                    ORDER BY day ASC
                """)
                summary["daily_chart"] = [dict(r) for r in cursor.fetchall()]

                self.send_json(summary)

            # Products list
            elif path == "/api/products":
                paginated = query.get("paginated", ["false"])[0].lower() == "true"
                if paginated:
                    page = int(query.get("page", ["1"])[0])
                    limit = int(query.get("limit", ["50"])[0])
                    category = query.get("category", ["TODAS"])[0]
                    search = query.get("search", [""])[0].strip()
                    alert = query.get("alert", ["TODOS"])[0]
                    
                    where_clauses = ["is_active = 1"]
                    params = []
                    
                    if category != "TODAS":
                        where_clauses.append("category = ?")
                        params.append(category)
                        
                    if search:
                        where_clauses.append("(name LIKE ? OR id LIKE ?)")
                        params.append(f"%{search}%")
                        params.append(f"%{search}%")
                        
                    if alert == "LOW_STOCK":
                        where_clauses.append("stock <= min_stock")
                    elif alert == "EXPIRED":
                        where_clauses.append("expiration_date IS NOT NULL AND expiration_date <= date('now', 'localtime')")
                        
                    where_str = " AND ".join(where_clauses)
                    
                    cursor.execute(f"SELECT COUNT(*) FROM products WHERE {where_str}", params)
                    total_records = cursor.fetchone()[0]
                    
                    offset = (page - 1) * limit
                    params.extend([limit, offset])
                    cursor.execute(f"""
                        SELECT p.*, s.name as supplier_name 
                        FROM products p
                        LEFT JOIN suppliers s ON p.supplier_id = s.id
                        WHERE {where_str}
                        ORDER BY p.name ASC
                        LIMIT ? OFFSET ?
                    """, params)
                    
                    products = [dict(row) for row in cursor.fetchall()]
                    import math
                    self.send_json({
                        "products": products,
                        "total": total_records,
                        "pages": math.ceil(total_records / limit) if limit > 0 else 1,
                        "page": page
                    })
                else:
                    cursor.execute("""
                        SELECT p.*, s.name as supplier_name 
                        FROM products p
                        LEFT JOIN suppliers s ON p.supplier_id = s.id
                        WHERE p.is_active = 1
                        ORDER BY p.name ASC
                        LIMIT 1000
                    """)
                    self.send_json([dict(row) for row in cursor.fetchall()])

            # Inventory Log list
            elif path == "/api/inventory-log":
                cursor.execute("""
                    SELECT l.*, p.name as product_name, p.category, p.cost_price, p.sale_price
                    FROM inventory_log l
                    JOIN products p ON l.product_id = p.id
                    ORDER BY l.date DESC LIMIT 200
                """)
                self.send_json([dict(row) for row in cursor.fetchall()])

            # Sales list
            elif path == "/api/sales":
                cursor.execute("SELECT * FROM sales ORDER BY date DESC LIMIT 100")
                sales = [dict(row) for row in cursor.fetchall()]
                for sale in sales:
                    cursor.execute("""
                        SELECT si.*, p.name as product_name 
                        FROM sale_items si
                        JOIN products p ON si.product_id = p.id
                        WHERE si.sale_id = ?
                    """, (sale["id"],))
                    sale["items"] = [dict(item) for item in cursor.fetchall()]
                self.send_json(sales)

            # Expenses list
            elif path == "/api/expenses":
                cursor.execute("SELECT * FROM expenses ORDER BY date DESC, id DESC")
                self.send_json([dict(row) for row in cursor.fetchall()])

            # Suppliers list
            elif path == "/api/suppliers":
                cursor.execute("SELECT * FROM suppliers WHERE is_active = 1 ORDER BY name ASC")
                self.send_json([dict(row) for row in cursor.fetchall()])

            # Debts (customers) list
            elif path == "/api/debts":
                cursor.execute("""
                    SELECT * FROM debts
                    ORDER BY
                        CASE WHEN status = 'ACTIVO' THEN 0 ELSE 1 END ASC,
                        total_debt DESC,
                        customer_name ASC
                """)
                self.send_json([dict(row) for row in cursor.fetchall()])

            # Settings
            elif path == "/api/settings":
                cursor.execute("SELECT key, value FROM settings WHERE key != 'system_password'")
                settings_dict = {row[0]: row[1] for row in cursor.fetchall()}
                
                # Add autostart status
                startup_dir = get_startup_path()
                autostart_enabled = False
                if startup_dir:
                    autostart_enabled = os.path.exists(os.path.join(startup_dir, "PulperiaReyDeReyes.lnk"))
                settings_dict["autostart_enabled"] = "true" if autostart_enabled else "false"
                
                self.send_json(settings_dict)

            # Debt logs for a specific customer
            elif re.match(r"^/api/debts/\d+/logs$", path):
                debt_id = int(path.split("/")[3])
                cursor.execute("SELECT * FROM debt_log WHERE debt_id = ? ORDER BY date DESC", (debt_id,))
                self.send_json([dict(row) for row in cursor.fetchall()])

            # Orders list
            elif path == "/api/orders":
                cursor.execute("""
                    SELECT o.*, s.name as supplier_name 
                    FROM orders o
                    JOIN suppliers s ON o.supplier_id = s.id
                    ORDER BY o.date DESC
                """)
                orders = [dict(row) for row in cursor.fetchall()]
                for o in orders:
                    cursor.execute("""
                        SELECT oi.*, p.name as product_name 
                        FROM order_items oi
                        JOIN products p ON oi.product_id = p.id
                        WHERE oi.order_id = ?
                    """, (o["id"],))
                    o["items"] = [dict(item) for item in cursor.fetchall()]
                self.send_json(orders)

            # Invoices list
            elif path == "/api/invoices":
                cursor.execute("""
                    SELECT i.*, s.name as supplier_name 
                    FROM invoices i
                    LEFT JOIN suppliers s ON i.supplier_id = s.id
                    ORDER BY i.date DESC
                """)
                self.send_json([dict(row) for row in cursor.fetchall()])

            # Backup API (export)
            elif path == "/api/backup":
                backup_data = {}
                tables = ["products", "inventory_log", "sales", "sale_items", "expenses", "suppliers", "orders", "order_items", "debts", "debt_log", "invoices", "supplier_payments"]
                for tbl in tables:
                    cursor.execute(f"SELECT * FROM {tbl}")
                    backup_data[tbl] = [dict(row) for row in cursor.fetchall()]
                self.send_json(backup_data)
                
            else:
                self.send_json({"error": "Ruta de API no encontrada"}, 404)

    def do_POST(self):
        content_length = int(self.headers.get('Content-Length', 0))
        post_data = self.rfile.read(content_length).decode('utf-8') if content_length > 0 else "{}"
        
        try:
            data = json.loads(post_data)
        except Exception:
            self.send_json({"error": "JSON inválido"}, 400)
            return

        url_parsed = urllib.parse.urlparse(self.path)
        path = url_parsed.path

        try:
            self.handle_api_post(path, data)
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.send_json({"error": str(e)}, 500)

    def handle_api_post(self, path, data):
        with DatabaseConnection() as conn:
            cursor = conn.cursor()

            # Add product
            if path == "/api/products":
                pid = data.get("id")
                # If no id, auto-generate barcode-like string
                if not pid:
                    cursor.execute("SELECT MAX(CAST(id AS INTEGER)) FROM products WHERE id GLOB '[0-9]*'")
                    max_id = cursor.fetchone()[0]
                    pid = str(int(max_id) + 1) if max_id else "740001"

                cursor.execute("""
                    INSERT INTO products (id, name, category, stock, cost_price, sale_price, expiration_date, supplier_id, min_stock, is_active)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 1)
                """, (
                    pid,
                    data.get("name"),
                    data.get("category"),
                    data.get("stock", 0.0),
                    data.get("cost_price", 0.0),
                    data.get("sale_price", 0.0),
                    data.get("expiration_date"),
                    data.get("supplier_id"),
                    data.get("min_stock", 0.0)
                ))
                
                # Log stock intake
                if float(data.get("stock", 0.0)) > 0:
                    cursor.execute("""
                        INSERT INTO inventory_log (product_id, type, quantity, reason, date)
                        VALUES (?, 'ENTRADA_AJUSTE', ?, 'Registro de producto', ?)
                    """, (pid, data.get("stock"), datetime.now().strftime("%Y-%m-%d %H:%M:%S")))

                conn.commit()
                self.send_json({"success": True, "product_id": pid})

            # Bulk import products from Excel
            elif path == "/api/products/bulk":
                products_list = data.get("products", [])
                imported_count = 0
                for p in products_list:
                    pid = str(p.get("id", "")).strip()
                    name = p.get("name")
                    category = p.get("category", "Otros")
                    stock = float(p.get("stock", 0.0))
                    cost_price = float(p.get("cost_price", 0.0))
                    sale_price = float(p.get("sale_price", 0.0))
                    min_stock = float(p.get("min_stock", 0.0))
                    
                    if not name:
                        continue
                        
                    if not pid:
                        cursor.execute("SELECT MAX(CAST(id AS INTEGER)) FROM products WHERE id GLOB '[0-9]*'")
                        max_row = cursor.fetchone()
                        max_id = max_row[0] if max_row else None
                        pid = str(int(max_id) + 1) if max_id else "740001"
                    
                    cursor.execute("""
                        INSERT OR REPLACE INTO products (id, name, category, stock, cost_price, sale_price, min_stock, is_active)
                        VALUES (?, ?, ?, ?, ?, ?, ?, 1)
                    """, (pid, name, category, stock, cost_price, sale_price, min_stock))
                    
                    if stock > 0:
                        cursor.execute("""
                            INSERT INTO inventory_log (product_id, type, quantity, reason, date)
                            VALUES (?, 'ENTRADA_AJUSTE', ?, 'Importación Excel', ?)
                        """, (pid, stock, datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
                    
                    imported_count += 1
                
                conn.commit()
                self.send_json({"success": True, "count": imported_count})

            # Record Manual Inventory Log (e.g. household consumption, loss, manual adjustment)
            elif path == "/api/inventory-log":
                pid = data.get("product_id")
                log_type = data.get("type") # 'ENTRADA_AJUSTE', 'SALIDA_PERDIDA', 'SALIDA_CASA', etc.
                qty = float(data.get("quantity", 0.0))
                reason = data.get("reason", "")
                date_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

                # Verify product exists
                cursor.execute("SELECT stock FROM products WHERE id = ?", (pid,))
                row = cursor.fetchone()
                if not row:
                    self.send_json({"error": "Producto no encontrado"}, 404)
                    return

                current_stock = row[0]
                new_stock = current_stock
                if log_type.startswith("ENTRADA"):
                    new_stock += qty
                elif log_type.startswith("SALIDA"):
                    new_stock -= qty

                cursor.execute("UPDATE products SET stock = ? WHERE id = ?", (new_stock, pid))
                cursor.execute("""
                    INSERT INTO inventory_log (product_id, type, quantity, reason, date)
                    VALUES (?, ?, ?, ?, ?)
                """, (pid, log_type, qty, reason, date_str))

                conn.commit()
                self.send_json({"success": True, "new_stock": new_stock})

            # Record Sale
            elif path == "/api/sales":
                payment_method = data.get("payment_method", "EFECTIVO")
                cust_name = data.get("customer_name")
                cust_debt_id = data.get("customer_debt_id")
                items = data.get("items", []) # List of {product_id, quantity, unit_price}
                client_sale_id = data.get("client_sale_id")

                if not items:
                    self.send_json({"error": "Debe agregar al menos un producto"}, 400)
                    return

                # Begin a deferred/immediate transaction
                conn.execute("BEGIN IMMEDIATE TRANSACTION")
                try:
                    # Duplicate check using client_sale_id
                    if client_sale_id:
                        cursor.execute("SELECT id, total_amount FROM sales WHERE client_sale_id = ?", (str(client_sale_id),))
                        existing_row = cursor.fetchone()
                        if existing_row:
                            conn.commit()
                            self.send_json({"success": True, "sale_id": existing_row[0], "total": existing_row[1], "message": "Duplicado omitido"})
                            return

                    total_amount = 0.0
                    total_cost = 0.0
                    date_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

                    # Insert sale record first (temporary totals)
                    cursor.execute("""
                        INSERT INTO sales (date, total_amount, total_cost, payment_method, customer_name, customer_debt_id, client_sale_id)
                        VALUES (?, 0.0, 0.0, ?, ?, ?, ?)
                    """, (date_str, payment_method, cust_name, cust_debt_id, client_sale_id))
                    sale_id = cursor.lastrowid

                    # Add items and update stocks
                    for item in items:
                        pid = item.get("product_id")
                        qty = float(item.get("quantity"))
                        
                        cursor.execute("SELECT stock, cost_price, sale_price, name FROM products WHERE id = ? AND is_active = 1", (pid,))
                        p_row = cursor.fetchone()
                        if not p_row:
                            raise Exception(f"Producto con ID {pid} no existe o está inactivo.")
                        
                        cost = p_row["cost_price"]
                        price = float(item.get("unit_price", p_row["sale_price"]))
                        
                        # Prevent negative stock
                        if p_row["stock"] < qty:
                            raise Exception(f"Stock insuficiente para '{p_row['name']}'. Disponible: {p_row['stock']}, Solicitado: {qty}")
                        
                        total_amount += qty * price
                        total_cost += qty * cost

                        # Decrement stock
                        new_stock = p_row["stock"] - qty
                        cursor.execute("UPDATE products SET stock = ? WHERE id = ?", (new_stock, pid))
                        
                        # Log exit
                        cursor.execute("""
                            INSERT INTO inventory_log (product_id, type, quantity, reason, date)
                            VALUES (?, 'SALIDA_VENTA', ?, ?, ?)
                        """, (pid, qty, f"Venta #{sale_id}", date_str))

                        # Insert sale item
                        cursor.execute("""
                            INSERT INTO sale_items (sale_id, product_id, quantity, unit_cost, unit_price)
                            VALUES (?, ?, ?, ?, ?)
                        """, (sale_id, pid, qty, cost, price))

                    # Update sale total
                    cursor.execute("UPDATE sales SET total_amount = ?, total_cost = ? WHERE id = ?", (total_amount, total_cost, sale_id))

                    # Handle customer debt ("Fiado")
                    if payment_method == "CREDITO" and cust_debt_id:
                        cursor.execute("SELECT total_debt, limit_amount, customer_name, status FROM debts WHERE id = ?", (cust_debt_id,))
                        d_row = cursor.fetchone()
                        if d_row:
                            new_debt = round(d_row["total_debt"] + total_amount, 2)
                            # Validate credit limit
                            if new_debt > d_row["limit_amount"]:
                                raise Exception(f"Límite de crédito excedido para {d_row['customer_name']}. Límite: C${d_row['limit_amount']:.2f}, Deuda resultante: C${new_debt:.2f}")

                            # Reactivate customer if they were INACTIVO
                            cursor.execute(
                                "UPDATE debts SET total_debt = ?, status = 'ACTIVO' WHERE id = ?",
                                (new_debt, cust_debt_id)
                            )

                            # Log debt cargo
                            cursor.execute("""
                                INSERT INTO debt_log (debt_id, date, type, amount, sale_id, reference)
                                VALUES (?, ?, 'CARGO', ?, ?, ?)
                            """, (cust_debt_id, date_str, total_amount, sale_id, f"Compra a crédito Venta #{sale_id}"))

                    conn.commit()
                    self.send_json({"success": True, "sale_id": sale_id, "total": total_amount})
                except Exception as e:
                    conn.rollback()
                    raise e

            # Record Expense
            elif path == "/api/expenses":
                cursor.execute("""
                    INSERT INTO expenses (date, description, amount, type)
                    VALUES (?, ?, ?, ?)
                """, (
                    data.get("date", datetime.now().strftime("%Y-%m-%d")),
                    data.get("description"),
                    float(data.get("amount")),
                    data.get("type", "NEGOCIO") # 'NEGOCIO' | 'PERSONAL'
                ))
                conn.commit()
                self.send_json({"success": True, "expense_id": cursor.lastrowid})

            # Add Supplier
            elif path == "/api/suppliers":
                cursor.execute("""
                    INSERT INTO suppliers (name, contact, phone, is_active)
                    VALUES (?, ?, ?, 1)
                """, (data.get("name"), data.get("contact"), data.get("phone")))
                conn.commit()
                self.send_json({"success": True, "supplier_id": cursor.lastrowid})

            # Add Customer Debt Account
            elif path == "/api/debts":
                cursor.execute("""
                    INSERT INTO debts (customer_name, customer_phone, total_debt, limit_amount)
                    VALUES (?, ?, 0.0, ?)
                """, (
                    data.get("customer_name"),
                    data.get("customer_phone"),
                    float(data.get("limit_amount", 999999.0))
                ))
                conn.commit()
                self.send_json({"success": True, "debt_id": cursor.lastrowid})

            # Record Customer Debt Payment (Abono)
            elif re.match(r"^/api/debts/\d+/pay$", path):
                debt_id = int(path.split("/")[3])
                amount = float(data.get("amount", 0.0))
                ref = data.get("reference", "Abono a cuenta")
                date_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

                # Validate amount is positive
                if amount <= 0:
                    self.send_json({"error": "El monto del abono debe ser mayor que cero"}, 400)
                    return

                cursor.execute("SELECT total_debt, customer_name FROM debts WHERE id = ?", (debt_id,))
                d_row = cursor.fetchone()
                if not d_row:
                    self.send_json({"error": "Cuenta de deuda no encontrada"}, 404)
                    return

                current_debt = d_row["total_debt"]

                # Validate amount does not exceed current debt
                if amount > current_debt:
                    self.send_json({
                        "error": f"El abono (C${amount:.2f}) supera la deuda actual (C${current_debt:.2f}). Ingrese un monto igual o menor."
                    }, 400)
                    return

                new_debt = round(current_debt - amount, 2)
                # Auto-set status based on resulting debt
                new_status = 'INACTIVO' if new_debt <= 0 else 'ACTIVO'
                new_debt = max(0.0, new_debt)  # safety floor

                cursor.execute(
                    "UPDATE debts SET total_debt = ?, status = ? WHERE id = ?",
                    (new_debt, new_status, debt_id)
                )

                # Log transaction
                cursor.execute("""
                    INSERT INTO debt_log (debt_id, date, type, amount, reference)
                    VALUES (?, ?, 'ABONO', ?, ?)
                """, (debt_id, date_str, amount, ref))

                conn.commit()
                self.send_json({"success": True, "new_debt": new_debt, "new_status": new_status})

            # Create Order to Supplier
            elif path == "/api/orders":
                sup_id = data.get("supplier_id")
                date_str = data.get("date", datetime.now().strftime("%Y-%m-%d"))
                items = data.get("items", []) # list of {product_id, quantity, unit_cost}
                
                total_cost = sum(float(it.get("quantity")) * float(it.get("unit_cost")) for it in items)
                
                cursor.execute("""
                    INSERT INTO orders (date, supplier_id, status, total_cost)
                    VALUES (?, ?, 'PENDIENTE', ?)
                """, (date_str, sup_id, total_cost))
                order_id = cursor.lastrowid
                
                for it in items:
                    cursor.execute("""
                        INSERT INTO order_items (order_id, product_id, quantity, unit_cost)
                        VALUES (?, ?, ?, ?)
                    """, (order_id, it.get("product_id"), float(it.get("quantity")), float(it.get("unit_cost"))))
                    
                conn.commit()
                self.send_json({"success": True, "order_id": order_id})

            # Save / Record Invoice
            elif path == "/api/invoices":
                sup_id = data.get("supplier_id")
                inv_num = data.get("invoice_number")
                date_str = data.get("date", datetime.now().strftime("%Y-%m-%d"))
                total_amt = float(data.get("total_amount", 0.0))
                status = data.get("status", "PENDIENTE") # 'PAGADA' | 'PENDIENTE'
                comments = data.get("comments", "")
                
                file_data = data.get("file_data") # Base64 encoded file
                file_name = data.get("file_name") # original file name
                
                file_path = None
                if file_data and file_name:
                    # Clean filename
                    file_name_clean = re.sub(r'[^a-zA-Z0-9_.-]', '_', file_name)
                    # Unique filename
                    unique_name = f"{datetime.now().strftime('%Y%m%d%H%M%S')}_{file_name_clean}"
                    full_path = os.path.join(UPLOAD_DIR, unique_name)
                    
                    # Decode and write
                    header, encoded = file_data.split(",", 1) if "," in file_data else ("", file_data)
                    binary_data = base64.b64decode(encoded)
                    with open(full_path, "wb") as f:
                        f.write(binary_data)
                    file_path = f"/uploads/invoices/{unique_name}"

                cursor.execute("""
                    INSERT INTO invoices (supplier_id, invoice_number, date, total_amount, status, file_path, comments)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                """, (sup_id, inv_num, date_str, total_amt, status, file_path, comments))
                
                conn.commit()
                self.send_json({"success": True, "invoice_id": cursor.lastrowid})

            # Restore Backup Database
            elif path == "/api/backup/restore":
                # Ensure the backup schema matches
                tables = ["products", "inventory_log", "sales", "sale_items", "expenses", "suppliers", "orders", "order_items", "debts", "debt_log", "invoices", "supplier_payments"]
                
                # Verify keys in payload
                for tbl in tables:
                    if tbl not in data:
                        self.send_json({"error": f"Falta la tabla {tbl} en el respaldo"}, 400)
                        return

                # Delete all existing data and reload
                for tbl in tables:
                    cursor.execute(f"DELETE FROM {tbl}")
                    
                # Insert rows
                for tbl in tables:
                    rows = data[tbl]
                    if not rows:
                        continue
                    
                    # Build insert query dynamically
                    cols = rows[0].keys()
                    placeholders = ", ".join(["?"] * len(cols))
                    col_names = ", ".join(cols)
                    query = f"INSERT INTO {tbl} ({col_names}) VALUES ({placeholders})"
                    
                    for r in rows:
                        vals = [r[col] for col in cols]
                        cursor.execute(query, vals)

                conn.commit()
                self.send_json({"success": True, "message": "Base de datos restaurada correctamente"})

            # Save General Settings
            elif path == "/api/settings":
                for key in ["store_name", "store_logo", "store_address", "store_phone", "store_owner", "store_currency"]:
                    if key in data:
                        cursor.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)", (key, str(data[key])))
                conn.commit()
                self.send_json({"success": True})

            # Verify Login Password
            elif path == "/api/login":
                password = data.get("password")
                cursor.execute("SELECT value FROM settings WHERE key = 'system_password'")
                stored_password = cursor.fetchone()[0]
                if password == stored_password:
                    self.send_json({"success": True})
                else:
                    self.send_json({"success": False, "error": "Contraseña incorrecta"}, 401)

            # Change Access Password
            elif path == "/api/settings/change-password":
                current = data.get("current_password")
                new_pass = data.get("new_password")
                cursor.execute("SELECT value FROM settings WHERE key = 'system_password'")
                stored = cursor.fetchone()[0]
                if current == stored:
                    cursor.execute("UPDATE settings SET value = ? WHERE key = 'system_password'", (new_pass,))
                    conn.commit()
                    self.send_json({"success": True})
                else:
                    self.send_json({"success": False, "error": "Contraseña actual incorrecta"}, 400)

            # Toggle startup autostart
            elif path == "/api/settings/autostart":
                enabled = data.get("enabled", False)
                success = toggle_autostart(enabled)
                self.send_json({"success": success})

            # Shutdown server
            elif path == "/api/server/shutdown":
                self.send_json({"success": True, "message": "Apagando servidor..."})
                import threading
                import time
                def shut():
                    time.sleep(1)
                    os._exit(0)
                threading.Thread(target=shut).start()
                return

            # Clean Database Records
            elif path == "/api/cleanup":
                clean_type = data.get("type")
                if clean_type == "household":
                    cursor.execute("DELETE FROM inventory_log WHERE type = 'SALIDA_CASA'")
                elif clean_type == "expenses":
                    cursor.execute("DELETE FROM expenses")
                elif clean_type == "sales":
                    cursor.execute("DELETE FROM sales")
                    cursor.execute("DELETE FROM sale_items")
                elif clean_type == "debts":
                    cursor.execute("DELETE FROM debts")
                    cursor.execute("DELETE FROM debt_log")
                elif clean_type == "all":
                    tables = ["inventory_log", "sales", "sale_items", "expenses", "debts", "debt_log", "suppliers", "orders", "order_items", "invoices", "supplier_payments"]
                    for tbl in tables:
                        cursor.execute(f"DELETE FROM {tbl}")
                    cursor.execute("DELETE FROM products")
                conn.commit()
                self.send_json({"success": True})

            else:
                self.send_json({"error": "Ruta POST no encontrada"}, 404)

    def do_PUT(self):
        content_length = int(self.headers.get('Content-Length', 0))
        post_data = self.rfile.read(content_length).decode('utf-8') if content_length > 0 else "{}"
        
        try:
            data = json.loads(post_data)
        except Exception:
            self.send_json({"error": "JSON inválido"}, 400)
            return

        url_parsed = urllib.parse.urlparse(self.path)
        path = url_parsed.path

        try:
            self.handle_api_put(path, data)
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.send_json({"error": str(e)}, 500)

    def handle_api_put(self, path, data):
        with DatabaseConnection() as conn:
            cursor = conn.cursor()

            # Edit product
            if path.startswith("/api/products/"):
                pid = path.split("/")[3]
                
                cursor.execute("""
                    UPDATE products 
                    SET name = ?, category = ?, cost_price = ?, sale_price = ?, expiration_date = ?, supplier_id = ?, min_stock = ?
                    WHERE id = ?
                """, (
                    data.get("name"),
                    data.get("category"),
                    float(data.get("cost_price", 0.0)),
                    float(data.get("sale_price", 0.0)),
                    data.get("expiration_date"),
                    data.get("supplier_id"),
                    float(data.get("min_stock", 0.0)),
                    pid
                ))
                
                # Optional stock update log
                if "stock" in data:
                    new_stock = float(data.get("stock"))
                    cursor.execute("SELECT stock FROM products WHERE id = ?", (pid,))
                    old_stock = cursor.fetchone()[0]
                    if new_stock != old_stock:
                        cursor.execute("UPDATE products SET stock = ? WHERE id = ?", (new_stock, pid))
                        diff = new_stock - old_stock
                        log_type = "ENTRADA_AJUSTE" if diff > 0 else "SALIDA_AJUSTE"
                        cursor.execute("""
                            INSERT INTO inventory_log (product_id, type, quantity, reason, date)
                            VALUES (?, ?, ?, 'Ajuste manual de stock', ?)
                        """, (pid, log_type, abs(diff), datetime.now().strftime("%Y-%m-%d %H:%M:%S")))

                conn.commit()
                self.send_json({"success": True})

            # Edit Supplier
            elif path.startswith("/api/suppliers/"):
                sup_id = int(path.split("/")[3])
                cursor.execute("""
                    UPDATE suppliers 
                    SET name = ?, contact = ?, phone = ?
                    WHERE id = ?
                """, (data.get("name"), data.get("contact"), data.get("phone"), sup_id))
                conn.commit()
                self.send_json({"success": True})

            # Update Order Status (e.g. mark as RECEIVED)
            elif path.startswith("/api/orders/") and path.endswith("/status"):
                order_id = int(path.split("/")[3])
                status = data.get("status") # 'PENDIENTE' | 'RECIBIDO' | 'CANCELADO'
                
                # Fetch order details
                cursor.execute("SELECT status, supplier_id FROM orders WHERE id = ?", (order_id,))
                o_row = cursor.fetchone()
                if not o_row:
                    self.send_json({"error": "Pedido no encontrado"}, 404)
                    return
                
                old_status = o_row[0]
                
                if old_status == status:
                    self.send_json({"success": True, "message": "El estado ya es el mismo"})
                    return
                
                cursor.execute("UPDATE orders SET status = ? WHERE id = ?", (status, order_id))
                
                # If transition to RECIBIDO, update stock
                if status == "RECIBIDO" and old_status != "RECIBIDO":
                    cursor.execute("SELECT product_id, quantity, unit_cost FROM order_items WHERE order_id = ?", (order_id,))
                    items = cursor.fetchall()
                    
                    date_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    for it in items:
                        pid = it["product_id"]
                        qty = it["quantity"]
                        cost = it["unit_cost"]
                        
                        # Increment product stock and update cost price
                        cursor.execute("SELECT stock FROM products WHERE id = ?", (pid,))
                        p_row = cursor.fetchone()
                        if p_row:
                            new_stock = p_row[0] + qty
                            cursor.execute("""
                                UPDATE products 
                                SET stock = ?, cost_price = ?, supplier_id = ?
                                WHERE id = ?
                            """, (new_stock, cost, o_row["supplier_id"], pid))
                            
                            # Log inventory input
                            cursor.execute("""
                                INSERT INTO inventory_log (product_id, type, quantity, reason, date)
                                VALUES (?, 'ENTRADA_COMPRA', ?, ?, ?)
                            """, (pid, qty, f"Ingreso por Pedido #{order_id}", date_str))
                
                conn.commit()
                self.send_json({"success": True})
            else:
                self.send_json({"error": "Ruta PUT no encontrada"}, 404)

    def do_DELETE(self):
        url_parsed = urllib.parse.urlparse(self.path)
        path = url_parsed.path

        try:
            self.handle_api_delete(path)
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.send_json({"error": str(e)}, 500)

    def handle_api_delete(self, path):
        with DatabaseConnection() as conn:
            cursor = conn.cursor()

            # Soft delete product
            if path.startswith("/api/products/"):
                pid = path.split("/")[3]
                cursor.execute("UPDATE products SET is_active = 0 WHERE id = ?", (pid,))
                conn.commit()
                self.send_json({"success": True})

            # Delete Expense
            elif path.startswith("/api/expenses/"):
                exp_id = int(path.split("/")[3])
                cursor.execute("DELETE FROM expenses WHERE id = ?", (exp_id,))
                conn.commit()
                self.send_json({"success": True})

            # Soft delete Supplier
            elif path.startswith("/api/suppliers/"):
                sup_id = int(path.split("/")[3])
                cursor.execute("UPDATE suppliers SET is_active = 0 WHERE id = ?", (sup_id,))
                conn.commit()
                self.send_json({"success": True})

            # Delete Debt (Customer Account)
            elif path.startswith("/api/debts/"):
                debt_id = int(path.split("/")[3])
                cursor.execute("DELETE FROM debt_log WHERE debt_id = ?", (debt_id,))
                cursor.execute("DELETE FROM debts WHERE id = ?", (debt_id,))
                conn.commit()
                self.send_json({"success": True})

            # Delete Sale
            elif path.startswith("/api/sales/"):
                sale_id = int(path.split("/")[3])
                cursor.execute("SELECT product_id, quantity FROM sale_items WHERE sale_id = ?", (sale_id,))
                items = cursor.fetchall()
                for it in items:
                    pid, qty = it["product_id"], it["quantity"]
                    cursor.execute("UPDATE products SET stock = stock + ? WHERE id = ?", (qty, pid))
                cursor.execute("DELETE FROM sale_items WHERE sale_id = ?", (sale_id,))
                cursor.execute("DELETE FROM sales WHERE id = ?", (sale_id,))
                conn.commit()
                self.send_json({"success": True})

            # Delete Inventory Log Entry
            elif path.startswith("/api/inventory-log/"):
                log_id = int(path.split("/")[3])
                cursor.execute("SELECT product_id, quantity, type FROM inventory_log WHERE id = ?", (log_id,))
                log_row = cursor.fetchone()
                if log_row:
                    pid, qty, log_type = log_row["product_id"], log_row["quantity"], log_row["type"]
                    if log_type.startswith("SALIDA_"):
                        cursor.execute("UPDATE products SET stock = stock + ? WHERE id = ?", (qty, pid))
                    elif log_type.startswith("ENTRADA_"):
                        cursor.execute("UPDATE products SET stock = stock - ? WHERE id = ?", (qty, pid))
                cursor.execute("DELETE FROM inventory_log WHERE id = ?", (log_id,))
                conn.commit()
                self.send_json({"success": True})

            else:
                self.send_json({"error": "Ruta DELETE no encontrada"}, 404)


def run_server():
    """Start server — tries waitress first, falls back to built-in http.server."""
    init_db()
    create_desktop_shortcut()

    print("=" * 60)
    print("  PULPERÍA REY DE REYES — Sistema de Control Digital")
    print("=" * 60)
    print(f"  Base de datos inicializada correctamente.")
    print(f"")
    print(f"  Acceso en esta computadora:")
    print(f"    http://localhost:{PORT}")
    print(f"")
    print(f"  Acceso desde otros dispositivos en la misma WiFi:")
    print(f"    http://{LOCAL_IP}:{PORT}")
    print(f"")
    print(f"  Modo Caja Móvil (celular/tablet):")
    print(f"    http://{LOCAL_IP}:{PORT}/caja.html")
    print(f"")
    print(f"  No cierre esta ventana mientras use el sistema.")
    print("=" * 60)

    print(f"  Servidor iniciado (producción multi-hilo).")
    print("=" * 60)
    import socketserver
    class ThreadedHTTPServer(socketserver.ThreadingMixIn, http.server.HTTPServer):
        daemon_threads = True
    server_address = ('0.0.0.0', PORT)
    httpd = ThreadedHTTPServer(server_address, CustomRequestHandler)
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nServidor detenido.")
        httpd.server_close()


if __name__ == "__main__":
    run_server()
