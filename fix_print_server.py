#!/usr/bin/env python3
"""
Fix pour le problème d'impression - Utilise un serveur web local
Ce module intègre un mini serveur web dans l'application pour contourner les restrictions
"""

import os
import sys
import threading
import webbrowser
import tempfile
import http.server
import socketserver
from urllib.parse import urlparse
import time

class PrintServer:
    """Serveur web local pour l'impression"""
    
    def __init__(self, port=0):  # port=0 pour un port aléatoire
        self.port = port
        self.server = None
        self.thread = None
        self.html_content = ""
        self.temp_dir = None
        
    def start_server(self):
        """Démarre le serveur web local"""
        try:
            # Créer un gestionnaire de requêtes
            handler = http.server.SimpleHTTPRequestHandler
            
            # Créer le serveur
            self.server = socketserver.TCPServer(("", self.port), handler)
            
            # Obtenir le port réel (si port=0)
            if self.port == 0:
                self.port = self.server.server_address[1]
            
            print(f"🚀 Serveur d'impression démarré sur le port {self.port}")
            
            # Lancer le serveur dans un thread séparé
            self.thread = threading.Thread(target=self.server.serve_forever)
            self.thread.daemon = True
            self.thread.start()
            
            return True
            
        except Exception as e:
            print(f"❌ Erreur lors du démarrage du serveur : {e}")
            return False
    
    def stop_server(self):
        """Arrête le serveur web"""
        if self.server:
            self.server.shutdown()
            self.server.server_close()
            if self.thread:
                self.thread.join(timeout=1)
            print("✅ Serveur d'impression arrêté")
    
    def serve_html(self, html_content, filename="index.html"):
        """Sert le contenu HTML"""
        try:
            # Créer un dossier temporaire
            self.temp_dir = tempfile.mkdtemp()
            
            # Créer le fichier HTML
            html_file = os.path.join(self.temp_dir, filename)
            with open(html_file, 'w', encoding='utf-8') as f:
                f.write(html_content)
            
            # Changer le répertoire de travail
            original_cwd = os.getcwd()
            os.chdir(self.temp_dir)
            
            return html_file, original_cwd
            
        except Exception as e:
            print(f"❌ Erreur lors de la création du fichier HTML : {e}")
            return None, None
    
    def open_print_dialog(self, html_content, filename="index.html"):
        """Ouvre le dialogue d'impression via le serveur web"""
        try:
            # Démarrer le serveur
            if not self.start_server():
                return False
            
            # Servir le HTML
            html_file, original_cwd = self.serve_html(html_content, filename)
            if not html_file:
                return False
            
            # Construire l'URL
            url = f"http://localhost:{self.port}/{filename}"
            
            # Ouvrir dans le navigateur
            print(f"🌐 Ouverture de l'URL : {url}")
            webbrowser.open(url)
            
            # Attendre un peu pour que le navigateur charge
            time.sleep(2)
            
            # Retourner au répertoire original
            if original_cwd:
                os.chdir(original_cwd)
            
            return True
            
        except Exception as e:
            print(f"❌ Erreur lors de l'ouverture du dialogue d'impression : {e}")
            return False

# Fonction utilitaire pour intégrer dans main.py
def print_with_server(html_content, filename="print_invoice.html"):
    """Fonction principale pour imprimer via serveur web"""
    server = PrintServer()
    try:
        success = server.open_print_dialog(html_content, filename)
        if success:
            print("✅ Dialogue d'impression ouvert avec succès !")
            # Laisser le serveur tourner pendant 30 secondes
            time.sleep(30)
        else:
            print("❌ Échec de l'ouverture du dialogue d'impression")
        
        return success
        
    finally:
        server.stop_server()
        # Nettoyer le dossier temporaire
        if server.temp_dir and os.path.exists(server.temp_dir):
            import shutil
            try:
                shutil.rmtree(server.temp_dir)
            except:
                pass

if __name__ == "__main__":
    # Test du serveur
    test_html = """
    <!DOCTYPE html>
    <html>
    <head>
        <title>Test Impression</title>
        <style>
            body { font-family: Arial, sans-serif; padding: 20px; }
            .print-button { background: #000; color: white; padding: 10px 20px; border: none; cursor: pointer; }
        </style>
    </head>
    <body>
        <h1>Test d'impression avec serveur web</h1>
        <button class="print-button" onclick="window.print()">🖨️ IMPRIMER</button>
        <script>
            console.log("🚀 Test de l'impression via serveur web");
            console.log("🌐 Protocole : " + window.location.protocol);
            console.log("📍 URL : " + window.location.href);
        </script>
    </body>
    </html>
    """
    
    print("🧪 Test du serveur d'impression...")
    success = print_with_server(test_html, "test.html")
    if success:
        print("✅ Test réussi !")
    else:
        print("❌ Test échoué")