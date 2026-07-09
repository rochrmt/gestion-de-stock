import sqlite3
import hashlib
import os

def migrate_db():
    """Applique les migrations à la base de données si nécessaire."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    try:
        # --- Migration pour stock_movements ---
        cursor.execute("PRAGMA table_info(stock_movements)")
        columns = [info[1] for info in cursor.fetchall()]
        if 'remaining_quantity' not in columns:
            cursor.execute("ALTER TABLE stock_movements ADD COLUMN remaining_quantity REAL")
            print("Database migrated: Added 'remaining_quantity' to 'stock_movements'.")

        # --- Migration pour users (hachage de mot de passe) ---
        cursor.execute("PRAGMA table_info(users)")
        user_columns = [info[1] for info in cursor.fetchall()]
        if 'salt' not in user_columns:
            cursor.execute("ALTER TABLE users ADD COLUMN salt TEXT")
            print("Database migrated: Added 'salt' column to 'users'.")
            # Hasher le mot de passe admin par défaut s'il est en clair
            cursor.execute("SELECT password, salt FROM users WHERE username = 'admin'")
            admin_user = cursor.fetchone()
            if admin_user and admin_user[0] == 'admin' and admin_user[1] is None:
                salt = os.urandom(16).hex()
                hashed_password = hashlib.sha256(('admin' + salt).encode('utf-8')).hexdigest()
                cursor.execute("UPDATE users SET password = ?, salt = ? WHERE username = ?", (hashed_password, salt, 'admin'))
                print("Default admin password has been hashed.")
        
        conn.commit()
    except sqlite3.Error as e:
        print(f"Erreur lors de la migration de la base de données : {e}")
    finally:
        conn.close()

def init_db():
    """Initialise la base de données et crée les tables si elles n'existent pas.la créee si possible ou l'integrer directement dans la nouvelle base de données"""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()

    # Création de la table des produits
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS products (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        quantity_indicator TEXT,
        initial_quantity REAL NOT NULL,
        current_quantity REAL NOT NULL,
        alert_threshold REAL NOT NULL,
        purchase_price REAL NOT NULL,
        sell_price REAL NOT NULL,
        profit REAL,
        image_path TEXT,
        is_favorite INTEGER DEFAULT 0,
        category TEXT
    )
    """)

    # Création de la table des ventes
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS sales (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        product_id INTEGER,
        quantity_sold REAL NOT NULL,
        sale_date TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        total_price REAL NOT NULL,
        FOREIGN KEY (product_id) REFERENCES products (id) ON DELETE SET NULL
    )
    """)

    # Création de la table des mouvements de stock
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS stock_movements (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        product_id INTEGER,
        movement_type TEXT NOT NULL, -- 'entrée' or 'sortie'
        quantity_change REAL NOT NULL,
        movement_date TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        remaining_quantity REAL, -- Stock restant après le mouvement
        FOREIGN KEY (product_id) REFERENCES products (id) ON DELETE CASCADE
    )
    """)

    # Création de la table des utilisateurs (pour l'admin)
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT UNIQUE NOT NULL,
        password TEXT NOT NULL,
        role TEXT NOT NULL DEFAULT 'user',
        salt TEXT
    )
    """)
    
    # Création de la table des factures
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS invoices (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        invoice_number TEXT UNIQUE NOT NULL,
        client_name TEXT NOT NULL,
        client_phone TEXT,
        client_address TEXT,
        total_amount REAL NOT NULL,
        invoice_date TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        payment_method TEXT DEFAULT 'Espèce',
        status TEXT DEFAULT 'Payée'
    )
    """)

    # Création de la table des éléments de facture
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS invoice_items (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        invoice_id INTEGER,
        product_id INTEGER,
        quantity REAL NOT NULL,
        unit_price REAL NOT NULL,
        total_price REAL NOT NULL,
        FOREIGN KEY (invoice_id) REFERENCES invoices (id) ON DELETE CASCADE,
        FOREIGN KEY (product_id) REFERENCES products (id) ON DELETE SET NULL
    )
    """)

    # Insérer un admin par défaut si la table est vide
    cursor.execute("SELECT * FROM users WHERE username = 'admin'")
    if cursor.fetchone() is None:
        salt = os.urandom(16).hex()
        hashed_password = hashlib.sha256(('admin' + salt).encode('utf-8')).hexdigest()
        cursor.execute("INSERT INTO users (username, password, role, salt) VALUES (?, ?, ?, ?)", ('admin', hashed_password, 'admin', salt))

    # Insérer un utilisateur par défaut si aucun utilisateur régulier n'existe
    cursor.execute("SELECT * FROM users WHERE username = 'user'")
    if cursor.fetchone() is None:
        salt = os.urandom(16).hex()
        hashed_password = hashlib.sha256(('user' + salt).encode('utf-8')).hexdigest()
        cursor.execute("INSERT INTO users (username, password, role, salt) VALUES (?, ?, ?, ?)", ('user', hashed_password, 'user', salt))

    conn.commit()
    conn.close()
    
    # Appeler les migrations après l'initialisation de base pour s'assurer que tout est à jour
    migrate_db()

def check_user_credentials(username, password):
    """Vérifie les identifiants d'un utilisateur (admin ou user régulier) en utilisant le hachage."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    cursor.execute("SELECT password, salt FROM users WHERE username = ?", (username,))
    user_data = cursor.fetchone()
    conn.close()
    
    if user_data:
        stored_password_hash, salt = user_data
        # Vérifier si le mot de passe fourni correspond au hash stocké
        provided_password_hash = hashlib.sha256((password + salt).encode('utf-8')).hexdigest()
        if provided_password_hash == stored_password_hash:
            return True
    return False

def check_user_credentials_passwordless(username):
    """Vérifie uniquement le nom d'utilisateur pour une connexion sans mot de passe."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    cursor.execute("SELECT username FROM users WHERE username = ?", (username,))
    user_data = cursor.fetchone()
    conn.close()
    
    return user_data is not None

def check_admin_credentials(username, password):
    """Vérifie les identifiants de l'admin en utilisant le hachage."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    cursor.execute("SELECT password, salt FROM users WHERE username = ? AND role = 'admin'", (username,))
    user_data = cursor.fetchone()
    conn.close()
    
    if user_data:
        stored_password_hash, salt = user_data
        # Vérifier si le mot de passe fourni correspond au hash stocké
        provided_password_hash = hashlib.sha256((password + salt).encode('utf-8')).hexdigest()
        if provided_password_hash == stored_password_hash:
            return True
    return False

def change_user_credentials(old_username, old_password, new_username, new_password):
    """Change le nom d'utilisateur et/ou le mot de passe d'un utilisateur (admin ou régulier)."""
    if not check_user_credentials(old_username, old_password):
        return False, "Ancien nom d’utilisateur ou mot de passe incorrect."

    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    
    try:
        # Si le nom d'utilisateur doit être changé
        if new_username and new_username != old_username:
            cursor.execute("UPDATE users SET username = ? WHERE username = ?", (new_username, old_username))

        # Si le mot de passe doit être changé
        if new_password:
            new_salt = os.urandom(16).hex()
            new_hashed_password = hashlib.sha256((new_password + new_salt).encode('utf-8')).hexdigest()
            # Le nom d'utilisateur de référence est le nouveau s'il a été changé
            current_username = new_username if new_username else old_username
            cursor.execute("UPDATE users SET password = ?, salt = ? WHERE username = ?", (new_hashed_password, new_salt, current_username))
        
        conn.commit()
        return True, "Informations d'identification mises à jour avec succès."
    except sqlite3.IntegrityError:
        conn.rollback()
        return False, "Ce nom d'utilisateur est déjà pris."
    except sqlite3.Error as e:
        conn.rollback()
        return False, f"Erreur de base de données: {e}"
    finally:
        conn.close()

def change_admin_credentials(old_username, old_password, new_username, new_password):
    """Change le nom d'utilisateur et/ou le mot de passe d'un admin."""
    if not check_admin_credentials(old_username, old_password):
        return False, "Ancien nom d’utilisateur ou mot de passe incorrect."

    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    
    try:
        # Si le nom d'utilisateur doit être changé
        if new_username and new_username != old_username:
            cursor.execute("UPDATE users SET username = ? WHERE username = ?", (new_username, old_username))

        # Si le mot de passe doit être changé
        if new_password:
            new_salt = os.urandom(16).hex()
            new_hashed_password = hashlib.sha256((new_password + new_salt).encode('utf-8')).hexdigest()
            # Le nom d'utilisateur de référence est le nouveau s'il a été changé
            current_username = new_username if new_username else old_username
            cursor.execute("UPDATE users SET password = ?, salt = ? WHERE username = ?", (new_hashed_password, new_salt, current_username))
        
        conn.commit()
        return True, "Informations d'identification mises à jour avec succès."
    except sqlite3.IntegrityError:
        conn.rollback()
        return False, "Ce nom d'utilisateur est déjà pris."
    except sqlite3.Error as e:
        conn.rollback()
        return False, f"Erreur de base de données: {e}"
    finally:
        conn.close()

def get_stock_movements_by_date(start_date, end_date):
    """Récupère les mouvements de stock pour un intervalle de dates donné."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    query = """
    SELECT p.name, sm.movement_type, sm.quantity_change, sm.movement_date, sm.remaining_quantity
    FROM stock_movements sm
    JOIN products p ON sm.product_id = p.id
    WHERE sm.movement_date BETWEEN ? AND ?
    ORDER BY sm.movement_date DESC
    """
    cursor.execute(query, (start_date, end_date))
    movements = cursor.fetchall()
    conn.close()
    return movements

def record_stock_movement(product_id, movement_type, quantity_change):
    """Enregistre un mouvement de stock et le stock restant."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    
    # Obtenir la quantité actuelle (qui est le stock restant après la mise à jour)
    cursor.execute("SELECT current_quantity FROM products WHERE id = ?", (product_id,))
    remaining_quantity = cursor.fetchone()[0]
    
    cursor.execute("""
        INSERT INTO stock_movements (product_id, movement_type, quantity_change, remaining_quantity) 
        VALUES (?, ?, ?, ?)
    """, (product_id, movement_type, quantity_change, remaining_quantity))
    
    conn.commit()
    conn.close()

def record_sale(product_id, quantity_sold, total_price):
    """Enregistre une vente dans la base de données."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    cursor.execute("INSERT INTO sales (product_id, quantity_sold, total_price) VALUES (?, ?, ?)",
                   (product_id, quantity_sold, total_price))
    conn.commit()
    conn.close()


def get_product_by_id(product_id):
    """Récupère un seul produit par son ID."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM products WHERE id = ?", (product_id,))
    product = cursor.fetchone()
    conn.close()
    return product

def update_product(product_id, data):
    """Met à jour un produit existant dans la base de données."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()

    # On récupère la quantité initiale pour calculer le coût unitaire.
    cursor.execute("SELECT initial_quantity FROM products WHERE id = ?", (product_id,))
    result = cursor.fetchone()
    initial_quantity = result[0] if result else 0

    # Calcul du bénéfice potentiel sur le stock actuel
    if initial_quantity > 0:
        unit_buy_price = data['purchase_price'] / initial_quantity
        profit = (data['sell_price'] - unit_buy_price) * data['current_quantity']
    else:
        # Si la quantité initiale est 0, le coût d'achat unitaire est nul. Le profit est le revenu total.
        profit = data['sell_price'] * data['current_quantity']

    query = """UPDATE products SET
        name = ?,
        quantity_indicator = ?,
        current_quantity = ?,
        alert_threshold = ?,
        purchase_price = ?,
        sell_price = ?,
        profit = ?,
        category = ?,
        image_path = ?
    WHERE id = ?"""
    
    params = (data['name'], data['quantity_indicator'], data['current_quantity'], 
              data['alert_threshold'], data['purchase_price'], data['sell_price'], 
              profit, data['category'], data['image_path'], product_id)

    cursor.execute(query, params)
    conn.commit()
    conn.close()

def delete_product(product_id):
    """Supprime un produit de la base de données."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    cursor.execute("DELETE FROM products WHERE id = ?", (product_id,))
    conn.commit()
    conn.close()

def get_sales_by_date(start_date, end_date):
    """Récupère les ventes dans un intervalle de dates, avec le nom du produit."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    query = """
    SELECT p.name, s.quantity_sold, s.total_price, s.sale_date
    FROM sales s
    JOIN products p ON s.product_id = p.id
    WHERE s.sale_date BETWEEN ? AND ?
    ORDER BY s.sale_date DESC
    """
    cursor.execute(query, (start_date, end_date))
    sales = cursor.fetchall()
    conn.close()
    return sales

def get_sales_details_by_date(start_date, end_date):
    """Récupère les détails des ventes pour un intervalle de dates donné."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    query = """
    SELECT p.name, s.quantity_sold, s.total_price, s.sale_date, p.current_quantity, p.purchase_price, p.initial_quantity
    FROM sales s
    JOIN products p ON s.product_id = p.id
    WHERE s.sale_date BETWEEN ? AND ?
    ORDER BY s.sale_date DESC
    """
    cursor.execute(query, (start_date, end_date))
    sales_details = cursor.fetchall()
    conn.close()
    return sales_details

def toggle_favorite_status(product_id, current_status):
    """Inverse le statut de favori d'un produit."""
    new_status = 1 - current_status
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    cursor.execute("UPDATE products SET is_favorite = ? WHERE id = ?", (new_status, product_id))
    conn.commit()
    conn.close()

def get_monthly_sales_summary(year):

    """Récupère le total des ventes agrégé par mois pour une année donnée."""

    conn = sqlite3.connect('stock_manager.db')

    cursor = conn.cursor()

    query = """

    SELECT

        strftime('%m', sale_date) as month,

        SUM(total_price) as total_sales

    FROM sales

    WHERE strftime('%Y', sale_date) = ?

    GROUP BY month

    ORDER BY month ASC

    """

    cursor.execute(query, (str(year),))

    sales_summary = cursor.fetchall()

    conn.close()

    return sales_summary


def get_weekly_sales_summary():

    """Récupère le total des ventes agrégé par jour pour les 7 derniers jours."""

    conn = sqlite3.connect('stock_manager.db')

    cursor = conn.cursor()

    query = """

    SELECT

        strftime('%Y-%m-%d', sale_date) as day,

        SUM(total_price) as total_sales

    FROM sales

    WHERE sale_date >= date('now', '-6 days')

    GROUP BY day

    ORDER BY day ASC

    """

    cursor.execute(query)

    sales_summary = cursor.fetchall()

    conn.close()

    return sales_summary


def get_distinct_categories():
    """Récupère une liste de toutes les catégories de produits distinctes."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    cursor.execute("SELECT DISTINCT category FROM products WHERE category IS NOT NULL AND category != '' ORDER BY category ASC")
    categories = [row[0] for row in cursor.fetchall()]
    conn.close()
    return categories

def update_product_quantity(product_id, quantity_change):
    """Met à jour la quantité d'un produit spécifique."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    cursor.execute("UPDATE products SET current_quantity = current_quantity + ? WHERE id = ?", (quantity_change, product_id))
    conn.commit()
    conn.close()

def get_all_products(search_query=None, category=None):
    """Récupère les produits avec des filtres optionnels pour la recherche et la catégorie."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    
    query = "SELECT * FROM products"
    params = []
    conditions = []

    if search_query:
        conditions.append("(name LIKE ? OR category LIKE ? OR sell_price LIKE ?)")
        params.extend([f"%{search_query}%", f"%{search_query}%", f"%{search_query}%"])
    
    if category:
        conditions.append("category = ?")
        params.append(category)

    if conditions:
        query += " WHERE " + " AND ".join(conditions)

    query += " ORDER BY is_favorite DESC, name ASC"

    cursor.execute(query, params)
    products = cursor.fetchall()
    conn.close()
    return products

def add_product(name, quantity_indicator, initial_quantity, alert_threshold, purchase_price, sell_price, category, image_path=None, is_favorite=0):
    """Ajoute un nouveau produit à la base de données."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()

    profit = (sell_price * initial_quantity) - purchase_price

    cursor.execute("""
    INSERT INTO products (name, quantity_indicator, initial_quantity, current_quantity, alert_threshold, purchase_price, sell_price, profit, category, image_path, is_favorite)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (name, quantity_indicator, initial_quantity, initial_quantity, alert_threshold, purchase_price, sell_price, profit, category, image_path, is_favorite))

    conn.commit()
    conn.close()

def get_total_sales():
    """Calcule le total des ventes pour les produits existants."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    query = """
    SELECT SUM(s.total_price)
    FROM sales s
    JOIN products p ON s.product_id = p.id
    """
    cursor.execute(query)
    total_sales = cursor.fetchone()[0]
    conn.close()
    return total_sales if total_sales is not None else 0

def get_total_profit():
    """Calcule le bénéfice total de toutes les ventes de produits existants."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    query = """
    SELECT SUM(
        s.quantity_sold * (
            p.sell_price - (
                CASE
                    WHEN p.initial_quantity > 0 THEN p.purchase_price / p.initial_quantity
                    ELSE 0
                END
            )
        )
    )
    FROM sales s
    JOIN products p ON s.product_id = p.id
    """
    cursor.execute(query)
    total_profit = cursor.fetchone()[0]
    conn.close()
    return total_profit if total_profit is not None else 0

def get_product_count():
    """Compte le nombre total de produits."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    cursor.execute("SELECT COUNT(*) FROM products")
    count = cursor.fetchone()[0]
    conn.close()
    return count

def get_low_stock_products(limit=5):
    """Récupère les produits dont le stock est inférieur ou égal au seuil d'alerte."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    cursor.execute("""
        SELECT name, current_quantity, alert_threshold
        FROM products
        WHERE current_quantity <= alert_threshold
        ORDER BY current_quantity ASC
        LIMIT ?
    """, (limit,))
    products = cursor.fetchall()
    conn.close()
    return products

def get_best_selling_products(limit=5):
    """Récupère les produits les plus vendus en termes de quantité."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    cursor.execute("""
        SELECT p.name, SUM(s.quantity_sold) as total_quantity
        FROM sales s
        JOIN products p ON s.product_id = p.id
        GROUP BY p.name
        ORDER BY total_quantity DESC
        LIMIT ?
    """, (limit,))
    products = cursor.fetchall()
    conn.close()
    return products

def record_invoice(client_name, client_phone, client_address, total_amount, payment_method='Espèce', status='Payée'):
    """Enregistre une nouvelle facture et retourne son ID."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    
    # Générer un numéro de facture unique
    import datetime
    today = datetime.datetime.now() + datetime.timedelta(hours=1)  # Ajouter 1 heure pour Bangui
    invoice_number = f"FAC-{today.strftime('%Y%m%d')}-{int(today.timestamp())}"
    
    cursor.execute("""
        INSERT INTO invoices (invoice_number, client_name, client_phone, client_address, 
                            total_amount, payment_method, status)
        VALUES (?, ?, ?, ?, ?, ?, ?)
    """, (invoice_number, client_name, client_phone, client_address, 
          total_amount, payment_method, status))
    
    invoice_id = cursor.lastrowid
    conn.commit()
    conn.close()
    
    return invoice_id, invoice_number

def record_invoice_item(invoice_id, product_id, quantity, unit_price, total_price):
    """Enregistre un élément de facture."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    
    cursor.execute("""
        INSERT INTO invoice_items (invoice_id, product_id, quantity, unit_price, total_price)
        VALUES (?, ?, ?, ?, ?)
    """, (invoice_id, product_id, quantity, unit_price, total_price))
    
    conn.commit()
    conn.close()

def get_invoice_by_id(invoice_id):
    """Récupère les détails d'une facture par son ID."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    
    cursor.execute("SELECT * FROM invoices WHERE id = ?", (invoice_id,))
    invoice = cursor.fetchone()
    
    conn.close()
    return invoice

def get_invoice_items(invoice_id):
    """Récupère tous les éléments d'une facture."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    
    cursor.execute("""
        SELECT ii.*, p.name as product_name
        FROM invoice_items ii
        JOIN products p ON ii.product_id = p.id
        WHERE ii.invoice_id = ?
    """, (invoice_id,))
    
    items = cursor.fetchall()
    conn.close()
    
    return items

def get_all_invoices(limit=50):
    """Récupère toutes les factures avec une limite optionnelle."""
    conn = sqlite3.connect('stock_manager.db')
    cursor = conn.cursor()
    
    cursor.execute("""
        SELECT * FROM invoices 
        ORDER BY invoice_date DESC 
        LIMIT ?
    """, (limit,))
    
    invoices = cursor.fetchall()
    conn.close()
    
    return invoices

if __name__ == '__main__':
    init_db()
    print("Base de données initialisée avec succès.")