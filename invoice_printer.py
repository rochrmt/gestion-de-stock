#!/usr/bin/env python3
"""
Nouvelle méthode d'impression directe PDF/imprimante
"""

import os
import tempfile
from datetime import datetime
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import inch, mm
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.platypus import Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_RIGHT, TA_LEFT
import subprocess
import platform

def create_invoice_pdf(invoice_data, invoice_items, output_path):
    """Crée un PDF de facture professionnel"""
    
    # Configuration
    page_width, page_height = A4
    margin = 20*mm
    
    # Créer le canvas PDF
    c = canvas.Canvas(output_path, pagesize=A4)
    
    # Police
    c.setFont("Helvetica-Bold", 16)
    
    # En-tête avec logo
    logo_path = "logo/LOGO Global -it.png"
    if os.path.exists(logo_path):
        try:
            c.drawImage(logo_path, margin, page_height - 40*mm - 15*mm, 
                       width=40*mm, height=20*mm, preserveAspectRatio=True)
        except:
            pass
    
    # Titre FACTURE
    c.setFont("Helvetica-Bold", 20)
    c.drawString(page_width/2 - 30*mm, page_height - 30*mm, "FACTURE")
    
    # Informations de la facture
    c.setFont("Helvetica", 12)
    y_position = page_height - 60*mm
    
    # Numéro et date
    c.drawString(margin, y_position, f"N° Facture: {invoice_data[1]}")
    c.drawString(page_width - 100*mm, y_position, f"Date: {invoice_data[6]}")
    
    # Informations client
    y_position -= 20*mm
    c.setFont("Helvetica-Bold", 12)
    c.drawString(margin, y_position, "CLIENT:")
    c.setFont("Helvetica", 11)
    c.drawString(margin, y_position - 6*mm, f"Nom: {invoice_data[2]}")
    if invoice_data[3]:
        c.drawString(margin, y_position - 12*mm, f"Tél: {invoice_data[3]}")
    if invoice_data[4]:
        c.drawString(margin, y_position - 18*mm, f"Adresse: {invoice_data[4]}")
    
    # Mode de paiement
    y_position -= 25*mm
    c.setFont("Helvetica-Bold", 12)
    c.drawString(margin, y_position, f"Mode de paiement: {invoice_data[7]}")
    
    # Tableau des produits
    y_position -= 15*mm
    
    # En-têtes du tableau
    c.setFont("Helvetica-Bold", 10)
    c.drawString(margin, y_position, "PRODUIT")
    c.drawString(100*mm, y_position, "QTE")
    c.drawString(130*mm, y_position, "PRIX UN.")
    c.drawString(160*mm, y_position, "TOTAL")
    
    # Ligne de séparation
    c.setLineWidth(1)
    c.line(margin, y_position - 3*mm, page_width - margin, y_position - 3*mm)
    
    # Produits
    y_position -= 10*mm
    c.setFont("Helvetica", 10)
    
    for item in invoice_items:
        product_name = item[2]
        quantity = item[3]
        unit_price = float(item[4])
        total_price = float(item[5])
        
        c.drawString(margin, y_position, product_name[:30])  # Limiter la longueur
        c.drawString(100*mm, y_position, str(quantity))
        c.drawString(130*mm, y_position, f"{unit_price:.2f} €")
        c.drawString(160*mm, y_position, f"{total_price:.2f} €")
        
        y_position -= 6*mm
        
        # Vérifier si on a besoin d'une nouvelle page
        if y_position < 50*mm:
            c.showPage()
            y_position = page_height - 30*mm
    
    # Total
    y_position -= 10*mm
    c.setFont("Helvetica-Bold", 12)
    c.drawString(130*mm, y_position, "TOTAL:")
    c.drawString(160*mm, y_position, f"{float(invoice_data[5]):.2f} €")
    
    # Ligne finale
    c.setLineWidth(2)
    c.line(130*mm, y_position - 3*mm, page_width - margin, y_position - 3*mm)
    
    # Pied de page
    c.setFont("Helvetica", 9)
    c.drawString(margin, 20*mm, "Merci de votre confiance. Pour toute question, n'hésitez pas à nous contacter.")
    
    c.save()
    return True

def print_pdf_direct(pdf_path):
    """Imprime le PDF directement sur l'imprimante par défaut"""
    
    system = platform.system()
    
    try:
        if system == "Windows":
            # Windows - utiliser la commande d'impression
            print("🖨️  Impression sur imprimante par défaut (Windows)...")
            
            # Méthode 1: Essayer avec SumatraPDF (léger et rapide)
            try:
                subprocess.run(["SumatraPDF.exe", "-print-to-default", "-exit-on-print", pdf_path], 
                               check=True, timeout=15)
                print("✅ Impression Windows réussie (SumatraPDF)")
                return True
            except:
                pass
                
            # Méthode 2: Essayer avec Adobe Reader
            try:
                subprocess.run(["AcroRd32.exe", "/t", pdf_path, ""], 
                               check=True, timeout=15)
                print("✅ Impression Windows réussie (Adobe Reader)")
                return True
            except:
                pass
                
            # Méthode 3: Ouvrir avec l'application par défaut en mode impression
            try:
                os.startfile(pdf_path, "print")
                print("✅ PDF envoyé à l'impression (Windows)")
                return True
            except:
                pass
                
        elif system == "Darwin":  # macOS
            print("🖨️  Impression sur imprimante par défaut (macOS)...")
            subprocess.run(["lp", pdf_path], check=True, timeout=15)
            print("✅ Impression macOS réussie")
            return True
            
        else:  # Linux
            print("🖨️  Impression sur imprimante par défaut (Linux)...")
            subprocess.run(["lp", pdf_path], check=True, timeout=15)
            print("✅ Impression Linux réussie")
            return True
            
    except subprocess.TimeoutExpired:
        print("⚠️  Délai d'impression dépassé")
        return False
    except Exception as e:
        print(f"❌ Erreur d'impression: {e}")
        return False
    
    return False

def print_invoice_direct(invoice_data, invoice_items):
    """Imprime une facture directement"""
    
    try:
        # Créer un fichier PDF temporaire
        with tempfile.NamedTemporaryFile(mode='wb', suffix='.pdf', delete=False) as tmp_file:
            pdf_path = tmp_file.name
        
        print(f"📄 Création du PDF: {pdf_path}")
        
        # Créer le PDF
        if create_invoice_pdf(invoice_data, invoice_items, pdf_path):
            print("✅ PDF créé avec succès")
            
            # Imprimer le PDF
            if print_pdf_direct(pdf_path):
                print("✅ Facture imprimée avec succès !")
                
                # Attendre un peu avant de supprimer le fichier
                import time
                time.sleep(2)
                
                # Nettoyer le fichier temporaire
                try:
                    os.remove(pdf_path)
                    print(f"🗑️  Fichier temporaire supprimé")
                except:
                    pass
                    
                return True
            else:
                print("❌ Échec de l'impression")
                return False
        else:
            print("❌ Échec de la création du PDF")
            return False
            
    except Exception as e:
        print(f"❌ Erreur: {e}")
        return False

if __name__ == "__main__":
    # Test avec des données factices
    test_invoice = (
        1,  # id
        "FAC-TEST-001",  # numero
        "Client Test",  # client
        "0123456789",  # telephone
        "123 Rue Test",  # adresse
        150.00,  # total
        "2026-01-30T10:00:00",  # date
        "Espèces"  # paiement
    )
    
    test_items = [
        (1, 1, "Produit Test 1", 2, 25.00, 50.00),
        (2, 1, "Produit Test 2", 1, 100.00, 100.00)
    ]
    
    print("🧪 TEST D'IMPRESSION DIRECTE")
    print("="*40)
    
    success = print_invoice_direct(test_invoice, test_items)
    
    if success:
        print("\n🎉 TEST RÉUSSI ! L'impression fonctionne.")
    else:
        print("\n❌ TEST ÉCHOUÉ. Vérifiez votre imprimante.")