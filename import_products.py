
import docx
import database

def import_products_from_docx(file_path):
    """Lit un fichier .docx, parse les produits et les ajoute à la base de données."""
    try:
        document = docx.Document(file_path)
        for para in document.paragraphs:
            line = para.text
            if line.strip(): # Ignorer les lignes vides
                try:
                    # Supposer le format: Nom, Indicateur, Qté Init, Seuil, Prix Achat, Prix Vente, Catégorie
                    parts = [p.strip() for p in line.split(',')]
                    if len(parts) == 7:
                        name, indicator, init_qty, threshold, buy_price, sell_price, category = parts
                        
                        # Conversion des types
                        init_qty = float(init_qty)
                        threshold = float(threshold)
                        buy_price = float(buy_price)
                        sell_price = float(sell_price)

                        database.add_product(
                            name=name,
                            quantity_indicator=indicator,
                            initial_quantity=init_qty,
                            alert_threshold=threshold,
                            purchase_price=buy_price,
                            sell_price=sell_price,
                            category=category
                        )
                        print(f"Produit ajouté : {name}")
                    else:
                        print(f"Ligne ignorée (format incorrect) : {line}")
                except ValueError as ve:
                    print(f"Erreur de conversion de données pour la ligne: {line} - {ve}")
                except Exception as e:
                    print(f"Erreur lors du traitement de la ligne : {line} - {e}")

    except FileNotFoundError:
        print(f"Erreur : Le fichier {file_path} n'a pas été trouvé.")
    except Exception as e:
        print(f"Une erreur inattendue est survenue : {e}")

if __name__ == "__main__":
    print("Début de l'importation des produits...")
    import_products_from_docx("Produits.docx")
    print("Importation terminée.")
