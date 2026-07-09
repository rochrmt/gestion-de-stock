#!/usr/bin/env python3
"""
Créer la structure de base de données complète
"""

import sqlite3
import os
from datetime import datetime

def creer_base_de_donnees_complete():
    """Créer toutes les tables nécessaires"""
    
    # Vérifier si la base existe
    if not os.path.exists('stock.db'):
        print("📁 Création d'une nouvelle base de données...")
    else:
        print("📁 Mise à jour de la base de données existante...")
    
    conn = sqlite3.connect('stock.db')
    cursor = conn.cursor()
    
    # Créer la table des factures
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS invoices (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            invoice_number TEXT NOT NULL UNIQUE,
            client_name TEXT NOT NULL,
            client_phone TEXT,
            client_address TEXT,
            payment_method TEXT NOT NULL,
            total_amount REAL NOT NULL,
            invoice_date TEXT NOT NULL,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    
    # Créer la table des éléments de facture
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS invoice_items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            invoice_id INTEGER NOT NULL,
            product_name TEXT NOT NULL,
            quantity INTEGER NOT NULL,
            unit_price REAL NOT NULL,
            total_price REAL NOT NULL,
            FOREIGN KEY (invoice_id) REFERENCES invoices (id) ON DELETE CASCADE
        )
    ''')
    
    # Créer la table des produits (si elle n'existe pas)
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS products (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            quantity INTEGER NOT NULL,
            price REAL NOT NULL,
            category TEXT,
            description TEXT,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    
    # Créer la table des ventes (si elle n'existe pas)
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS sales (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            product_id INTEGER NOT NULL,
            quantity INTEGER NOT NULL,
            unit_price REAL NOT NULL,
            total_price REAL NOT NULL,
            sale_date TEXT NOT NULL,
            payment_method TEXT NOT NULL,
            FOREIGN KEY (product_id) REFERENCES products (id)
        )
    ''')
    
    # Créer la table des utilisateurs (si elle n'existe pas)
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT NOT NULL UNIQUE,
            password TEXT NOT NULL,
            role TEXT NOT NULL DEFAULT 'user',
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    
    # Ajouter un utilisateur admin par défaut
    cursor.execute('''
        INSERT OR IGNORE INTO users (username, password, role)
        VALUES (?, ?, ?)
    ''', ('admin', 'admin123', 'admin'))
    
    conn.commit()
    
    # Afficher les statistiques
    cursor.execute("SELECT COUNT(*) FROM invoices")
    nb_factures = cursor.fetchone()[0]
    
    cursor.execute("SELECT COUNT(*) FROM products")
    nb_produits = cursor.fetchone()[0]
    
    cursor.execute("SELECT COUNT(*) FROM users")
    nb_users = cursor.fetchone()[0]
    
    conn.close()
    
    print("✅ Base de données créée/mise à jour avec succès !")
    print(f"   📋 {nb_factures} factures")
    print(f"   📦 {nb_produits} produits")
    print(f"   👤 {nb_users} utilisateurs")
    print(f"   🔑 Identifiants admin: admin/admin123")

def creer_factures_test():
    """Créer des factures de test"""
    
    conn = sqlite3.connect('stock.db')
    cursor = conn.cursor()
    
    # Créer des produits de test
    produits_test = [
        ('Ordinateur Portable', 10, 80000, 'Électronique', 'HP Pavilion 15'),
        ('Souris Sans Fil', 50, 15000, 'Accessoires', 'Logitech M185'),
        ('Clavier USB', 30, 25000, 'Accessoires', 'Logitech K120'),
        ('Casque Audio', 20, 15000, 'Audio', 'Sony MDR-ZX110'),
        ('Écran 24"', 15, 120000, 'Électronique', 'Samsung 24" FHD')
    ]
    
    for produit in produits_test:
        cursor.execute('''
            INSERT OR IGNORE INTO products (name, quantity, price, category, description)
            VALUES (?, ?, ?, ?, ?)
        ''', produit)
    
    # Créer quelques factures de test
    factures_test = [
        ('FAC-2024-001', 'Jean Dupont', '+225 07 07 07 07', 'Abidjan, Cocody', 'Espèces', 245000),
        ('FAC-2024-002', 'Marie Koné', '+225 05 05 05 05', 'Abidjan, Yopougon', 'Carte bancaire', 95000),
        ('FAC-2024-003', 'Paul Traoré', '+225 01 01 01 01', 'Abidjan, Treichville', 'Virement', 320000),
        ('FAC-TEST-001', 'Client Test', '+225 07 07 07 07', 'Abidjan, Côte d\'Ivoire', 'Espèces', 150000)
    ]
    
    for facture in factures_test:
        cursor.execute('''
            INSERT OR IGNORE INTO invoices (invoice_number, client_name, client_phone, client_address, payment_method, total_amount, invoice_date)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        ''', (*facture, datetime.now().strftime('%Y-%m-%d')))
        
        invoice_id = cursor.lastrowid
        
        if invoice_id:
            # Ajouter des éléments à la facture
            if 'FAC-2024-001' in facture[0]:
                items = [
                    (invoice_id, 'Ordinateur Portable', 1, 80000, 80000),
                    (invoice_id, 'Souris Sans Fil', 1, 15000, 15000),
                    (invoice_id, 'Casque Audio', 1, 15000, 15000)
                ]
            elif 'FAC-2024-002' in facture[0]:
                items = [
                    (invoice_id, 'Clavier USB', 1, 25000, 25000),
                    (invoice_id, 'Casque Audio', 1, 15000, 15000)
                ]
            elif 'FAC-2024-003' in facture[0]:
                items = [
                    (invoice_id, 'Écran 24"', 1, 120000, 120000),
                    (invoice_id, 'Clavier USB', 1, 25000, 25000),
                    (invoice_id, 'Souris Sans Fil', 1, 15000, 15000)
                ]
            elif 'FAC-TEST-001' in facture[0]:
                items = [
                    (invoice_id, 'Ordinateur Portable', 1, 80000, 80000),
                    (invoice_id, 'Souris Sans Fil', 2, 15000, 30000),
                    (invoice_id, 'Clavier USB', 1, 25000, 25000),
                    (invoice_id, 'Casque Audio', 1, 15000, 15000)
                ]
            
            for item in items:
                cursor.execute('''
                    INSERT INTO invoice_items (invoice_id, product_name, quantity, unit_price, total_price)
                    VALUES (?, ?, ?, ?, ?)
                ''', item)
    
    conn.commit()
    conn.close()
    
    print("✅ Données de test créées avec succès !")

if __name__ == "__main__":
    print("🎯 CRÉATION DE LA BASE DE DONNÉES COMPLETE")
    print("=" * 50)
    
    creer_base_de_donnees_complete()
    print()
    creer_factures_test()
    
    print("\n🎉 Base de données prête !")
    print("\n📋 Instructions :")
    print("1. Relancez l'application principale")
    print("2. Allez dans 'Historique des Factures'")
    print("3. Les factures apparaîtront maintenant")
    print("4. Testez l'impression avec FAC-TEST-001 !")
    print("\n💡 Identifiants de connexion : admin/admin123")