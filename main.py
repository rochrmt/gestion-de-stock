import ttkbootstrap as ttk
from ttkbootstrap.constants import *
import database
from datetime import datetime, time, timedelta
import os
from PIL import Image, ImageTk
from ttkbootstrap.dialogs import Messagebox, Querybox
from ttkbootstrap.widgets.scrolled import ScrolledFrame
from ttkbootstrap.widgets import DateEntry
import sys


# Importations pour le graphique
try:
    import matplotlib.pyplot as plt
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
except ImportError:
    FigureCanvasTkAgg = None # Gérer le cas où matplotlib n'est pas installé

# Importation pour Word
try:
    from docx import Document
    from docx.shared import Inches, Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.style import WD_STYLE_TYPE
    from docx.oxml.shared import OxmlElement, qn
    from docx.dml.color import RGBColor
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

# Importation pour le serveur d'impression
try:
    from fix_print_server import print_with_server
    PRINT_SERVER_AVAILABLE = True
except ImportError:
    PRINT_SERVER_AVAILABLE = False



class StockManagerApp(ttk.Window):
    def __init__(self):
        super().__init__(themename="superhero")  # Use a modern dark theme

        self.title("Gestion de Magasin - Connexion")
        
        # Centrer la fenêtre de connexion
        win_width = 600
        win_height = 550
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        x = int((screen_width / 2) - (win_width / 2))
        y = int((screen_height / 2) - (win_height / 2))
        self.geometry(f'{win_width}x{win_height}+{x}+{y}')

        # Variable pour stocker l'utilisateur connecté
        self.current_user = None
        
        # Initialiser la base de données avant la connexion pour s'assurer que l'utilisateur par défaut existe
        database.init_db()
        
        # Afficher la fenêtre de connexion
        self.show_main_login_window()

    def show_main_login_window(self):
        """Affiche le formulaire de connexion principal pour accéder à l'application."""
        # Effacer tout contenu existant
        for widget in self.winfo_children():
            widget.destroy()

        frame = ttk.Frame(self, padding=40)
        frame.pack(fill=BOTH, expand=True)

        # En-tête
        header = ttk.Label(frame, text="Connexion", font=('-size 24 -weight bold'))
        header.pack(pady=(0, 40))

        # Sous-titre
        subtitle = ttk.Label(frame, text="Gestion de Magasin", font=('-size 14'))
        subtitle.pack(pady=(0, 30))

        # Formulaire avec Grid
        form_frame = ttk.Frame(frame)
        form_frame.pack(fill=X)
        form_frame.grid_columnconfigure(1, weight=1)

        ttk.Label(form_frame, text="Nom d'utilisateur:", font=('-size 13')).grid(row=0, column=0, sticky=W, pady=10)
        user_entry = ttk.Entry(form_frame, font=('-size 13'))
        user_entry.grid(row=0, column=1, sticky=EW, padx=(15, 0))
        user_entry.focus()

        ttk.Label(form_frame, text="Mot de passe:", font=('-size 13')).grid(row=1, column=0, sticky=W, pady=10)
        pass_entry = ttk.Entry(form_frame, show="*", font=('-size 13'))
        pass_entry.grid(row=1, column=1, sticky=EW, padx=(15, 0))

        # Message d'erreur (caché par défaut)
        error_label = ttk.Label(frame, text="", foreground="red", font=('-size 11'))
        error_label.pack(pady=(10, 0))

        def handle_main_login():
            username = user_entry.get()
            password = pass_entry.get()
            
            if not username or not password:
                error_label.config(text="Veuillez remplir tous les champs.")
                return
            
            if database.check_user_credentials(username, password):
                self.current_user = username
                self.initialize_main_app()
            else:
                error_label.config(text="Nom d'utilisateur ou mot de passe incorrect.")
                pass_entry.delete(0, 'end')

        # Bouton de connexion
        button_frame = ttk.Frame(frame)
        button_frame.pack(fill=X, pady=(30, 0))

        login_button = ttk.Button(button_frame, text="Connexion", command=handle_main_login, bootstyle="primary")
        login_button.pack(fill=X, ipady=10, pady=(0, 10))
        self.bind("<Return>", lambda e: login_button.invoke())

        change_pass_button = ttk.Button(button_frame, text="Changer de mot de passe", command=self.open_user_change_password_window, bootstyle="link.TButton")
        change_pass_button.pack(fill=X)

    def open_user_change_password_window(self):
        """Ouvre une fenêtre pour permettre à un utilisateur de changer ses identifiants."""
        change_window = ttk.Toplevel(self)
        change_window.title("Changer les identifiants")

        # Centrer la fenêtre
        win_width = 700
        win_height = 650
        screen_width = change_window.winfo_screenwidth()
        screen_height = change_window.winfo_screenheight()
        x = int((screen_width / 2) - (win_width / 2))
        y = int((screen_height / 2) - (win_height / 2))
        change_window.geometry(f'{win_width}x{win_height}+{x}+{y}')

        change_window.transient(self)
        change_window.grab_set()

        frame = ttk.Frame(change_window, padding=30)
        frame.pack(fill=BOTH, expand=True)

        ttk.Label(frame, text="Mise à jour des informations", font=('-size 18 -weight bold')).pack(pady=(0, 30))

        form_frame = ttk.Frame(frame)
        form_frame.pack(fill=X, expand=True)
        form_frame.grid_columnconfigure(1, weight=1)

        fields = {
            "Ancien nom d'utilisateur": ttk.Entry(form_frame, font=('-size 13')),
            "Ancien mot de passe": ttk.Entry(form_frame, show="*", font=('-size 13')),
            "Nouveau nom d'utilisateur": ttk.Entry(form_frame, font=('-size 13')),
            "Nouveau mot de passe": ttk.Entry(form_frame, show="*", font=('-size 13')),
            "Confirmer le nouveau mot de passe": ttk.Entry(form_frame, show="*", font=('-size 13'))
        }

        for i, (label, entry) in enumerate(fields.items()):
            ttk.Label(form_frame, text=f"{label}:", font=('-size 13')).grid(row=i, column=0, sticky=W, pady=10, padx=(0, 15))
            entry.grid(row=i, column=1, sticky=EW)
        
        fields["Ancien nom d'utilisateur"].focus()

        def handle_change():
            old_username = fields["Ancien nom d'utilisateur"].get()
            old_pass = fields["Ancien mot de passe"].get()
            new_username = fields["Nouveau nom d'utilisateur"].get()
            new_pass = fields["Nouveau mot de passe"].get()
            confirm_pass = fields["Confirmer le nouveau mot de passe"].get()

            if not old_username or not old_pass:
                Messagebox.show_error("L'ancien nom d'utilisateur et l'ancien mot de passe sont obligatoires.", "Erreur", parent=change_window)
                return

            if new_pass != confirm_pass:
                Messagebox.show_error("Le nouveau mot de passe et sa confirmation ne correspondent pas.", "Erreur", parent=change_window)
                return
            
            if not new_username and not new_pass:
                Messagebox.show_info("Aucune modification n'a été spécifiée.", "Information", parent=change_window)
                return

            success, message = database.change_user_credentials(old_username, old_pass, new_username, new_pass)
            if success:
                Messagebox.show_info(message, "Succès", parent=change_window)
                change_window.destroy()
            else:
                Messagebox.show_error(message, "Échec de la mise à jour", parent=change_window)

        button_frame = ttk.Frame(frame)
        button_frame.pack(fill=X, pady=(30, 0))
        button_frame.grid_columnconfigure((0, 1), weight=1)

        save_button = ttk.Button(button_frame, text="Sauvegarder", command=handle_change, bootstyle="success")
        save_button.grid(row=0, column=0, sticky=EW, padx=(0, 5), ipady=5)
        change_window.bind("<Return>", lambda e: save_button.invoke())

        cancel_button = ttk.Button(button_frame, text="Annuler", command=change_window.destroy, bootstyle="secondary")
        cancel_button.grid(row=0, column=1, sticky=EW, padx=(5, 0), ipady=5)

    def initialize_main_app(self):
        """Initialise l'application principale après authentification réussie."""
        # Effacer le formulaire de connexion
        for widget in self.winfo_children():
            widget.destroy()
        
        # Redimensionner et centrer la fenêtre pour l'application principale
        win_width = 1366
        win_height = 768
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        x = int((screen_width / 2) - (win_width / 2))
        y = int((screen_height / 2) - (win_height / 2))
        self.geometry(f'{win_width}x{win_height}+{x}+{y}')
        self.title("Gestion de Magasin")

        # --- Styles personnalisés pour améliorer la lisibilité ---
        style = ttk.Style()
        # Augmenter la police par défaut pour tous les widgets
        style.configure('.', font=('-size 11')) 
        style.configure("Compact.Treeview", rowheight=25) # Ajustez la valeur 25 si besoin
        style.configure("Compact.Treeview.Heading", font=('-size 11 -weight bold'))
        style.configure('TNotebook.Tab', font=('-size 12 -weight bold'))

        self.pending_sales = {}
        self.current_category = None
        self.selected_card = None

        # Main container
        self.container = ttk.Frame(self, style='bg.TFrame')
        self.container.pack(fill=BOTH, expand=True)
        self.container.grid_rowconfigure(0, weight=1)
        self.container.grid_columnconfigure(1, weight=1)

        # Sidebar
        self.create_sidebar()

        # Main content area
        self.main_content = ttk.Frame(self.container)
        self.main_content.grid(row=0, column=1, sticky="nsew")

        self.vendor_frame = ttk.Frame(self.main_content)
        self.admin_frame = ttk.Frame(self.main_content)

        self.create_vendor_widgets()
        self.create_admin_widgets()

        self.show_vendor_view()

        # --- Bouton Contact ---
        contact_btn = ttk.Button(self, text="Contactez-nous", command=self.show_contact_info, bootstyle="secondary")
        contact_btn.pack(side=BOTTOM, fill=X, padx=10, pady=(5, 10))

    def logout(self):
        """Déconnecte l'utilisateur et revient à l'écran de connexion."""
        self.current_user = None
        self.title("Gestion de Magasin - Connexion")
        
        # Effacer tout le contenu
        for widget in self.winfo_children():
            widget.destroy()
        
        # Réinitialiser et centrer la taille de la fenêtre
        win_width = 600
        win_height = 550
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        x = int((screen_width / 2) - (win_width / 2))
        y = int((screen_height / 2) - (win_height / 2))
        self.geometry(f'{win_width}x{win_height}+{x}+{y}')
        
        # Afficher à nouveau l'écran de connexion
        self.show_main_login_window()

    def show_contact_info(self):
        Messagebox.show_info(
            title="Contact",
            message="Application créée par :\n\nRoch TENDE\nEmmanuel KOLANGBA\n\nTél : 72679175\nTél : 74691731",
            parent=self
        )

    def create_sidebar(self):
        sidebar = ttk.Frame(self.container, width=200, style="secondary.TFrame")
        sidebar.grid(row=0, column=0, sticky="ns")
        sidebar.grid_rowconfigure(1, weight=1)  # Allow middle section to expand

        # Logo or Title
        logo_frame = ttk.Frame(sidebar, style="secondary.TFrame")
        logo_frame.grid(row=0, column=0, sticky="ew", pady=20, padx=20)
        ttk.Label(logo_frame, text="MENU", font=('-size 20 -weight bold'), style="secondary.Inverse.TLabel").pack()

        # Navigation Buttons
        nav_frame = ttk.Frame(sidebar, style="secondary.TFrame")
        nav_frame.grid(row=1, column=0, sticky="nsew", pady=20)

        vendor_btn = ttk.Button(nav_frame, text="🛒 Vente", command=self.show_vendor_view, style="light-outline.TButton", padding=(20, 10))
        vendor_btn.pack(fill=X, pady=(5, 2), padx=10)

        admin_btn = ttk.Button(nav_frame, text="⚙️ Admin", command=self.open_login_window, style="light-outline.TButton", padding=(20, 10))
        admin_btn.pack(fill=X, pady=2, padx=10)

        # Logout button at the bottom
        logout_frame = ttk.Frame(sidebar, style="secondary.TFrame")
        logout_frame.grid(row=2, column=0, sticky="ew", padx=10, pady=(0, 20))
        
        logout_btn = ttk.Button(logout_frame, text="🚪 Déconnexion", command=self.logout, style="danger-outline.TButton", padding=(20, 10))
        logout_btn.pack(fill=X)

    def show_vendor_view(self):
        self.admin_frame.pack_forget()
        self.vendor_frame.pack(fill=BOTH, expand=True)
        self.title("Gestion de Magasin - Vendeur")
        self.display_categories()
        self.refresh_product_list()
        
        # Vérifier et afficher les alertes de stock bas à l'ouverture
        self.check_low_stock_alerts()

    def check_low_stock_alerts(self):
        """Vérifie les produits en stock bas et affiche une notification si nécessaire."""
        low_stock_products = database.get_low_stock_products()
        if low_stock_products:
            alert_messages = []
            for name, current_quantity, alert_threshold in low_stock_products:
                alert_messages.append(f"- {name} (Stock: {current_quantity:.0f}, Seuil: {alert_threshold:.0f})")
            
            alert_summary = "\n".join(alert_messages)
            Messagebox.show_warning(
                title="⚠️ Alertes de stock bas",
                message=f"Les produits suivants ont atteint leur seuil d'alerte :\n\n{alert_summary}",
                parent=self
            )

    def show_admin_view(self):
        self.vendor_frame.pack_forget()
        self.admin_frame.pack(fill=BOTH, expand=True)
        self.title("Gestion de Magasin - Admin")
        self.display_dashboard_data()
        self.display_sales_report()
        self.refresh_admin_product_list()
        self.display_stock_movements()

    def open_login_window(self):
        login_window = ttk.Toplevel(self)
        login_window.title("Connexion Admin")
        
        # Centrer la fenêtre
        win_width = 450
        win_height = 400
        screen_width = login_window.winfo_screenwidth()
        screen_height = login_window.winfo_screenheight()
        x = int((screen_width / 2) - (win_width / 2))
        y = int((screen_height / 2) - (win_height / 2))
        login_window.geometry(f'{win_width}x{win_height}+{x}+{y}')

        login_window.transient(self)
        login_window.grab_set()

        frame = ttk.Frame(login_window, padding=30)
        frame.pack(fill=BOTH, expand=True)

        header = ttk.Label(frame, text="Accès Administrateur", font=('-size 18 -weight bold'))
        header.pack(pady=(0, 30))

        # Formulaire avec Grid
        form_frame = ttk.Frame(frame)
        form_frame.pack(fill=X)
        form_frame.grid_columnconfigure(1, weight=1)

        ttk.Label(form_frame, text="Nom d’utilisateur:", font=('-size 13')).grid(row=0, column=0, sticky=W, pady=10)
        user_entry = ttk.Entry(form_frame, font=('-size 13'))
        user_entry.grid(row=0, column=1, sticky=EW, padx=(15, 0))
        user_entry.focus()

        ttk.Label(form_frame, text="Mot de passe:", font=('-size 13')).grid(row=1, column=0, sticky=W, pady=10)
        pass_entry = ttk.Entry(form_frame, show="*", font=('-size 13'))
        pass_entry.grid(row=1, column=1, sticky=EW, padx=(15, 0))

        def handle_login():
            username = user_entry.get()
            password = pass_entry.get()
            if database.check_admin_credentials(username, password):
                login_window.destroy()
                self.show_admin_view()
            else:
                Messagebox.show_error("Nom d’utilisateur ou mot de passe incorrect.", "Échec de la connexion", parent=login_window)

        # Boutons
        button_frame = ttk.Frame(frame)
        button_frame.pack(fill=X, pady=(30, 0))
        button_frame.grid_columnconfigure(0, weight=1)

        login_button = ttk.Button(button_frame, text="Connexion", command=handle_login, bootstyle="primary")
        login_button.grid(row=0, column=0, sticky=EW, ipady=5, pady=(0, 10))
        login_window.bind("<Return>", lambda e: login_button.invoke())

        change_pass_button = ttk.Button(button_frame, text="Changer de mot de passe", command=self.open_change_password_window, bootstyle="link.TButton")
        change_pass_button.grid(row=1, column=0, sticky=EW)

    def open_change_password_window(self):
        change_window = ttk.Toplevel(self)
        change_window.title("Changer les informations d'identification")

        # Centrer la fenêtre
        win_width = 700
        win_height = 650
        screen_width = change_window.winfo_screenwidth()
        screen_height = change_window.winfo_screenheight()
        x = int((screen_width / 2) - (win_width / 2))
        y = int((screen_height / 2) - (win_height / 2))
        change_window.geometry(f'{win_width}x{win_height}+{x}+{y}')

        change_window.transient(self)
        change_window.grab_set()

        frame = ttk.Frame(change_window, padding=30)
        frame.pack(fill=BOTH, expand=True)

        ttk.Label(frame, text="Mise à jour des informations", font=('-size 18 -weight bold')).pack(pady=(0, 30))

        form_frame = ttk.Frame(frame)
        form_frame.pack(fill=X, expand=True)
        form_frame.grid_columnconfigure(1, weight=1)

        fields = {
            "Ancien nom d'utilisateur": ttk.Entry(form_frame, font=('-size 13')),
            "Ancien mot de passe": ttk.Entry(form_frame, show="*", font=('-size 13')),
            "Nouveau nom d'utilisateur": ttk.Entry(form_frame, font=('-size 13')),
            "Nouveau mot de passe": ttk.Entry(form_frame, show="*", font=('-size 13')),
            "Confirmer le nouveau mot de passe": ttk.Entry(form_frame, show="*", font=('-size 13'))
        }

        for i, (label, entry) in enumerate(fields.items()):
            ttk.Label(form_frame, text=f"{label}:", font=('-size 13')).grid(row=i, column=0, sticky=W, pady=10, padx=(0, 15))
            entry.grid(row=i, column=1, sticky=EW)
        
        fields["Ancien nom d'utilisateur"].focus()

        def handle_change():
            old_username = fields["Ancien nom d'utilisateur"].get()
            old_pass = fields["Ancien mot de passe"].get()
            new_username = fields["Nouveau nom d'utilisateur"].get()
            new_pass = fields["Nouveau mot de passe"].get()
            confirm_pass = fields["Confirmer le nouveau mot de passe"].get()

            if not old_username or not old_pass:
                Messagebox.show_error("L'ancien nom d'utilisateur et l'ancien mot de passe sont obligatoires.", "Erreur", parent=change_window)
                return

            if new_pass != confirm_pass:
                Messagebox.show_error("Le nouveau mot de passe et sa confirmation ne correspondent pas.", "Erreur", parent=change_window)
                return
            
            if not new_username and not new_pass:
                Messagebox.show_info("Aucune modification n'a été spécifiée.", "Information", parent=change_window)
                return

            success, message = database.change_admin_credentials(old_username, old_pass, new_username, new_pass)
            if success:
                Messagebox.show_info(message, "Succès", parent=change_window)
                change_window.destroy()
            else:
                Messagebox.show_error(message, "Échec de la mise à jour", parent=change_window)

        button_frame = ttk.Frame(frame)
        button_frame.pack(fill=X, pady=(30, 0))
        button_frame.grid_columnconfigure((0, 1), weight=1)

        save_button = ttk.Button(button_frame, text="Sauvegarder", command=handle_change, bootstyle="success")
        save_button.grid(row=0, column=0, sticky=EW, padx=(0, 5), ipady=5)
        change_window.bind("<Return>", lambda e: save_button.invoke())

        cancel_button = ttk.Button(button_frame, text="Annuler", command=change_window.destroy, bootstyle="secondary")
        cancel_button.grid(row=0, column=1, sticky=EW, padx=(5, 0), ipady=5)


    def create_admin_widgets(self):
        header_frame = ttk.Frame(self.admin_frame, padding=(10, 10))
        header_frame.pack(fill=X)
        
        ttk.Label(header_frame, text="Panneau d'Administration", font=('-size 18 -weight bold')).pack(side=LEFT)
        ttk.Button(header_frame, text="Déconnexion", command=self.show_vendor_view, bootstyle="secondary").pack(side=RIGHT)

        self.tabview = ttk.Notebook(self.admin_frame, bootstyle="primary")
        self.tabview.pack(fill=BOTH, expand=True, padx=10, pady=(0,10))

        dashboard_tab = ttk.Frame(self.tabview, padding=10)
        product_management_tab = ttk.Frame(self.tabview, padding=10)
        reports_tab = ttk.Frame(self.tabview, padding=10)
        stock_movements_tab = ttk.Frame(self.tabview, padding=10)

        self.tabview.add(dashboard_tab, text="Tableau de Bord")
        self.tabview.add(product_management_tab, text="Gestion des Produits")
        self.tabview.add(reports_tab, text="Rapports")
        self.tabview.add(stock_movements_tab, text="Mouvements de Stock")

        # --- Onglet Tableau de Bord ---
        self.create_dashboard_widgets(dashboard_tab)

        # --- Onglet Gestion des Produits ---
        prod_button_frame = ttk.Frame(product_management_tab)
        prod_button_frame.pack(fill=X, pady=10)
        add_product_btn = ttk.Button(
            prod_button_frame, 
            text="➕ Ajouter un produit", 
            command=self.open_add_product_window, 
            bootstyle="success",
            width=20
        )
        add_product_btn.pack(side=LEFT, padx=5)
        
        # Bouton pour rafraîchir la liste des produits
        refresh_btn = ttk.Button(
            prod_button_frame, 
            text="🔄 Rafraîchir", 
            command=lambda: self.load_admin_products(),
            bootstyle="primary-outline",
            width=15
        )
        refresh_btn.pack(side=LEFT, padx=5)

        self.admin_products_frame = ScrolledFrame(product_management_tab, autohide=True)
        self.admin_products_frame.pack(fill=BOTH, expand=True, pady=5)

        # --- Onglet Rapports ---
        reports_tabview = ttk.Notebook(reports_tab)
        reports_tabview.pack(fill=BOTH, expand=True, padx=5, pady=5)
        sales_report_tab = ttk.Frame(reports_tabview, padding=10)
        charts_tab = ttk.Frame(reports_tabview, padding=10)
        reports_tabview.add(sales_report_tab, text="Rapport des Ventes")
        reports_tabview.add(charts_tab, text="Ventes de la semaine")

        # --- Sous-onglet Rapport des Ventes ---
        date_controls_frame = ttk.Frame(sales_report_tab)
        date_controls_frame.pack(fill=X, pady=5)
        self.sales_start_date_entry = DateEntry(date_controls_frame, bootstyle="primary", dateformat='%d/%m/%Y', firstweekday=0)
        self.sales_start_date_entry.pack(side=LEFT, padx=(0, 5), fill=X, expand=True)

        self.sales_end_date_entry = DateEntry(date_controls_frame, bootstyle="primary", dateformat='%d/%m/%Y', firstweekday=0)
        self.sales_end_date_entry.pack(side=LEFT, padx=5, fill=X, expand=True)

        ttk.Button(date_controls_frame, text="Afficher", command=self.display_sales_report, bootstyle="primary").pack(side=LEFT)
        ttk.Button(date_controls_frame, text="Aujourd'hui", command=self.display_today_sales_report, bootstyle="secondary").pack(side=LEFT, padx=5)
        ttk.Button(date_controls_frame, text="Imprimer", command=self.print_sales_report, bootstyle="info").pack(side=LEFT, padx=5)

        self.sales_report_frame = ScrolledFrame(sales_report_tab, autohide=True)
        self.sales_report_frame.pack(fill=BOTH, expand=True, pady=5)

        # --- Sous-onglet Graphique de la Semaine ---
        self.chart_frame = ttk.Frame(charts_tab)
        self.chart_frame.pack(fill=BOTH, expand=True, pady=5)
        self.chart_canvas = None

        if FigureCanvasTkAgg is None:
            ttk.Label(self.chart_frame, text="Veuillez installer la bibliothèque 'matplotlib' pour afficher les graphiques.\n(pip install matplotlib)", bootstyle="danger").pack(pady=20)
        else:
            # Lier l'affichage du graphique à la sélection de l'onglet
            reports_tabview.bind("<<NotebookTabChanged>>", self.on_reports_tab_selected)

        # --- Onglet Mouvements de Stock ---
        movements_controls_frame = ttk.Frame(stock_movements_tab)
        movements_controls_frame.pack(fill=X, pady=5)
        self.movements_start_date_entry = DateEntry(movements_controls_frame, dateformat='%d/%m/%Y', firstweekday=0)
        self.movements_start_date_entry.pack(side=LEFT, padx=(0, 5), fill=X, expand=True)

        self.movements_end_date_entry = DateEntry(movements_controls_frame, dateformat='%d/%m/%Y', firstweekday=0)
        self.movements_end_date_entry.pack(side=LEFT, padx=5, fill=X, expand=True)

        ttk.Button(movements_controls_frame, text="Afficher", command=self.display_stock_movements, bootstyle="primary").pack(side=LEFT)
        ttk.Button(movements_controls_frame, text="Exporter en CSV", command=self.export_stock_movements_to_csv, bootstyle="info").pack(side=LEFT, padx=10)

        self.stock_movements_frame = ScrolledFrame(stock_movements_tab, autohide=True)
        self.stock_movements_frame.pack(fill=BOTH, expand=True, pady=5)

    def create_dashboard_widgets(self, tab):
        # --- Cadre principal amélioré ---
        main_frame = ScrolledFrame(tab, autohide=True)
        main_frame.pack(fill=BOTH, expand=True)

        # Conteneur pour les widgets du tableau de bord
        content = ttk.Frame(main_frame, padding=20)
        content.pack(fill=BOTH, expand=True)
        content.grid_columnconfigure((0, 1, 2), weight=1) # Trois colonnes pour plus de flexibilité

        # --- Cartes KPI au design moderne ---
        kpi_frame = ttk.Frame(content)
        kpi_frame.grid(row=0, column=0, columnspan=3, sticky="ew", pady=(0, 20))
        kpi_frame.grid_columnconfigure((0, 1, 2), weight=1)

        # Carte 1: Chiffre d'affaires total
        sales_card = ttk.Frame(kpi_frame, style="primary.TFrame", padding=20)
        sales_card.grid(row=0, column=0, padx=(0, 10), sticky="ew")
        ttk.Label(sales_card, text="Chiffre d'Affaires Total", font=('-size 12'), style="primary.Inverse.TLabel").pack(fill=X)
        self.total_sales_label = ttk.Label(sales_card, text="- FCFA", font=('-size 28 -weight bold'), style="primary.Inverse.TLabel")
        self.total_sales_label.pack(fill=X, pady=(5,0))

        # Carte 2: Nombre de produits
        products_card = ttk.Frame(kpi_frame, style="info.TFrame", padding=20)
        products_card.grid(row=0, column=1, padx=10, sticky="ew")
        ttk.Label(products_card, text="Nombre de Produits", font=('-size 12'), style="info.Inverse.TLabel").pack(fill=X)
        self.product_count_label = ttk.Label(products_card, text="-", font=('-size 28 -weight bold'), style="info.Inverse.TLabel")
        self.product_count_label.pack(fill=X, pady=(5,0))

        # Carte 3: Bénéfice (Exemple, nécessite une logique de calcul)
        profit_card = ttk.Frame(kpi_frame, style="success.TFrame", padding=20)
        profit_card.grid(row=0, column=2, padx=(10, 0), sticky="ew")
        ttk.Label(profit_card, text="Bénéfice Total", font=('-size 12'), style="success.Inverse.TLabel").pack(fill=X)
        self.total_profit_label = ttk.Label(profit_card, text="- FCFA", font=('-size 28 -weight bold'), style="success.Inverse.TLabel")
        self.total_profit_label.pack(fill=X, pady=(5,0))

        # --- Tableaux de données améliorés ---
        # Meilleures Ventes
        best_selling_frame = ttk.Labelframe(content, text=" Meilleures Ventes ", bootstyle="success", padding=15)
        best_selling_frame.grid(row=1, column=0, columnspan=2, padx=(0, 10), sticky="nsew")
        best_selling_frame.grid_rowconfigure(0, weight=1)
        best_selling_frame.grid_columnconfigure(0, weight=1)
        
        self.best_selling_tree = ttk.Treeview(best_selling_frame, columns=("product", "quantity"), show="headings", style="Compact.Treeview", bootstyle="success")
        self.best_selling_tree.heading("product", text="Produit")
        self.best_selling_tree.heading("quantity", text="Quantité Vendue", anchor=E)
        self.best_selling_tree.column("product", stretch=True)
        self.best_selling_tree.column("quantity", width=120, anchor=E)
        self.best_selling_tree.grid(row=0, column=0, sticky="nsew")

        # Stock Faible
        low_stock_frame = ttk.Labelframe(content, text=" Produits à Stock Faible ", bootstyle="warning", padding=15)
        low_stock_frame.grid(row=1, column=2, sticky="nsew")
        low_stock_frame.grid_rowconfigure(0, weight=1)
        low_stock_frame.grid_columnconfigure(0, weight=1)

        self.low_stock_tree = ttk.Treeview(low_stock_frame, columns=("product", "quantity"), show="headings", style="Compact.Treeview", bootstyle="warning")
        self.low_stock_tree.heading("product", text="Produit")
        self.low_stock_tree.heading("quantity", text="Stock Restant", anchor=E)
        self.low_stock_tree.column("product", stretch=True)
        self.low_stock_tree.column("quantity", width=120, anchor=E)
        self.low_stock_tree.grid(row=0, column=0, sticky="nsew")

        # --- Actions Rapides ---
        actions_frame = ttk.Labelframe(content, text=" Actions Rapides ", bootstyle="secondary", padding=15)
        actions_frame.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(20, 0))
        actions_frame.grid_columnconfigure((0, 1, 2), weight=1)

        ttk.Button(actions_frame, text="➕ Ajouter un Produit", command=self.open_add_product_window, bootstyle="success-outline").grid(row=0, column=0, sticky="ew", padx=(0,5))
        ttk.Button(actions_frame, text="📄 Nouveau Rapport", command=lambda: self.tabview.select(2), bootstyle="info-outline").grid(row=0, column=1, sticky="ew", padx=5)
        ttk.Button(actions_frame, text="🔄 Rafraîchir", command=self.display_dashboard_data, bootstyle="primary-outline").grid(row=0, column=2, sticky="ew", padx=(5,0))


    def display_dashboard_data(self):
        total_sales = database.get_total_sales()
        product_count = database.get_product_count()
        total_profit = database.get_total_profit() # Assurez-vous que cette fonction existe dans database.py

        self.total_sales_label.config(text=f"{total_sales:.2f} FCFA")
        self.product_count_label.config(text=f"{product_count}")
        self.total_profit_label.config(text=f"{total_profit:.2f} FCFA")

        # Vider les Treeviews
        for i in self.best_selling_tree.get_children(): self.best_selling_tree.delete(i)
        for i in self.low_stock_tree.get_children(): self.low_stock_tree.delete(i)

        best_selling = database.get_best_selling_products()
        for name, total_quantity in best_selling:
            self.best_selling_tree.insert("", END, values=(name, f"{total_quantity:.0f}"))

        low_stock = database.get_low_stock_products()
        for name, current_quantity, alert_threshold in low_stock:
            self.low_stock_tree.insert("", END, values=(name, f"{current_quantity:.0f} (seuil: {alert_threshold:.0f})"))

    def _get_date_range_from_entries(self, start_date_entry, end_date_entry):
        try:
            start_date_str = start_date_entry.entry.get()
            end_date_str = end_date_entry.entry.get()
            start_date = datetime.strptime(start_date_str, '%d/%m/%Y').date()
            end_date = datetime.strptime(end_date_str, '%d/%m/%Y').date()
            start_dt = datetime.combine(start_date, time.min)
            end_dt = datetime.combine(end_date, time.max)
            return start_dt, end_dt
        except Exception:
            Messagebox.show_error("Date invalide", "Veuillez sélectionner une date valide au format JJ/MM/AAAA.", parent=self)
            return None, None

    def display_stock_movements(self):
        for widget in self.stock_movements_frame.winfo_children(): widget.destroy()
        
        start_dt, end_dt = self._get_date_range_from_entries(self.movements_start_date_entry, self.movements_end_date_entry)
        if not start_dt or not end_dt: return

        movements = database.get_stock_movements_by_date(start_dt, end_dt)
        if not movements:
            return ttk.Label(self.stock_movements_frame, text="Aucun mouvement pour la période sélectionnée.").pack(pady=10)

        # Créer le Treeview pour un affichage tabulaire
        columns = ("product", "type", "qty", "date", "remaining_stock")
        movements_tree = ttk.Treeview(
            self.stock_movements_frame,
            columns=columns,
            show="headings",
            bootstyle="primary",
            style="Compact.Treeview"
        )

        # Définir les en-têtes
        movements_tree.heading("product", text="Produit", anchor=W)
        movements_tree.heading("type", text="Type de Mouvement", anchor=W)
        movements_tree.heading("qty", text="Quantité", anchor=E)
        movements_tree.heading("date", text="Date", anchor=W)
        movements_tree.heading("remaining_stock", text="Stock Restant", anchor=E)

        # Définir la largeur des colonnes
        movements_tree.column("product", width=300)
        movements_tree.column("type", width=150, anchor=W)
        movements_tree.column("qty", width=100, anchor=E)
        movements_tree.column("date", width=180, anchor=W)
        movements_tree.column("remaining_stock", width=120, anchor=E)

        for name, mov_type, qty, date_str, remaining_qty in movements:
            formatted_date = (datetime.fromisoformat(date_str) + timedelta(hours=1)).strftime('%d/%m/%Y %H:%M:%S')
            remaining_stock_display = f"{remaining_qty:.0f}" if remaining_qty is not None else ""
            movements_tree.insert("", END, values=(name, mov_type.capitalize(), f"{qty:.0f}", formatted_date, remaining_stock_display))
        movements_tree.pack(fill=BOTH, expand=True)

    def export_stock_movements_to_csv(self):
        import csv
        start_dt, end_dt = self._get_date_range_from_entries(self.movements_start_date_entry, self.movements_end_date_entry)
        if not start_dt or not end_dt: return

        movements = database.get_stock_movements_by_date(start_dt, end_dt)
        if not movements:
            Messagebox.show_info("Aucun mouvement de stock à exporter pour la période sélectionnée.", "Export CSV", parent=self.admin_frame)
            return

        filename = f"rapport_mouvements_{start_dt.strftime('%Y%m%d')}_au_{end_dt.strftime('%Y%m%d')}.csv"
        try:
            with open(filename, 'w', newline='', encoding='utf-8') as f:
                writer = csv.writer(f)
                writer.writerow(["Produit", "Type de Mouvement", "Quantité", "Date", "Stock Restant"])
                for mov in movements:
                    name, mov_type, qty, date_str, remaining_qty = mov
                    formatted_date = (datetime.fromisoformat(date_str) + timedelta(hours=1)).strftime('%d/%m/%Y %H:%M:%S')
                    writer.writerow([name, mov_type.capitalize(), qty, formatted_date, remaining_qty])
            Messagebox.show_info(f"Le rapport a été exporté avec succès vers le fichier \n'{filename}'", "Export CSV", parent=self.admin_frame)
        except Exception as e:
            Messagebox.show_error(f"Une erreur est survenue lors de l'exportation du fichier : {e}", "Erreur d'export", parent=self.admin_frame)

    def create_vendor_widgets(self):
        self.left_panel = ttk.Frame(self.vendor_frame, padding=10)
        self.left_panel.pack(side=LEFT, fill=Y)
        
        ttk.Label(self.left_panel, text="Catégories", font=('-size 16 -weight bold')).pack(pady=10, fill=X)
        self.category_buttons_frame = ttk.Frame(self.left_panel)
        self.category_buttons_frame.pack(fill=BOTH, expand=True)

        right_frame = ttk.Frame(self.vendor_frame, padding=(0, 10, 10, 10))
        right_frame.pack(side=RIGHT, fill=BOTH, expand=True)

        top_bar_frame = ttk.Frame(right_frame)
        top_bar_frame.pack(fill=X, pady=(0, 10))

        # --- Search Bar ---
        # --- Search Bar ---
        search_frame = ttk.Frame(top_bar_frame, style='secondary.TFrame', padding=5)
        search_frame.pack(side=LEFT, fill=X, expand=True, padx=(0, 10))
        
        # Style personnalisé pour la barre de recherche
        style = ttk.Style()
        style.configure("Search.TEntry",
            fieldbackground="#2b3e50",
            foreground="white",
            insertcolor="white",
            borderwidth=0)
        
        style.configure("Search.TFrame",
            background="#2b3e50",
            borderwidth=1,
            relief="solid",
            bordercolor="#3e5771")

        # Créer un cadre pour la barre de recherche avec un fond personnalisé
        search_container = ttk.Frame(search_frame, style="Search.TFrame")
        search_container.pack(fill=X, expand=True)

        # Icône de recherche (utilisation d'un caractère Unicode)
        search_icon_label = ttk.Label(search_container, text="🔍", 
                                    font=('-size', '14'), 
                                    style="Search.TLabel",
                                    foreground="white")
        search_icon_label.pack(side=LEFT, padx=(10, 5))

        # Champ de recherche
        self.search_entry = ttk.Entry(search_container, style="Search.TEntry")
        self.search_entry.pack(side=LEFT, fill=X, expand=True, padx=(0, 5), ipady=5)
        
        # Bouton de réinitialisation
        self.clear_button = ttk.Button(search_container, text="✕", 
                                     style="Link.TButton",
                                     command=self.clear_search,
                                     cursor="hand2")
        self.clear_button.pack(side=RIGHT, padx=10)
        self.clear_button.pack_forget()  # Caché par défaut

        # Configuration des événements
        self.search_entry.bind("<KeyRelease>", self.on_search)
        self.search_entry.bind("<FocusIn>", self.on_search_focus_in)
        self.search_entry.bind("<FocusOut>", self.on_search_focus_out)

        # Placeholder
        self.placeholder = "Rechercher un produit..."
        self.search_entry.insert(0, self.placeholder)
        self.search_entry.config(foreground="grey")

        self.pending_sales_button = ttk.Button(top_bar_frame, text="Panier (0)", command=self.open_pending_sales_window, bootstyle="success")
        self.pending_sales_button.pack(side=LEFT, padx=10)
        self.pending_sales_button.config(cursor="hand2")

        # Bouton pour voir l'historique des factures
        self.invoices_history_button = ttk.Button(top_bar_frame, text="📋 Factures", command=self.open_invoices_history, bootstyle="info")
        self.invoices_history_button.pack(side=LEFT, padx=10)
        self.invoices_history_button.config(cursor="hand2")

        self.products_frame = ScrolledFrame(right_frame, autohide=True)
        self.products_frame.pack(fill=BOTH, expand=True)

    def clear_placeholder(self, event):
        if self.search_entry.get() == self.placeholder:
            self.search_entry.delete(0, "end")
            self.search_entry.config(foreground="white")

    def set_placeholder(self, event):
        if not self.search_entry.get():
            self.search_entry.insert(0, self.placeholder)
            self.search_entry.config(foreground="grey")

    def display_categories(self):
        for widget in self.category_buttons_frame.winfo_children(): widget.destroy()

        all_cat_style = "primary" if self.current_category is None else "primary-outline"
        all_cat_button = ttk.Button(self.category_buttons_frame, text="Toutes", command=lambda: self.on_category_selected(None), bootstyle=all_cat_style)
        all_cat_button.pack(fill=X, pady=3)
        all_cat_button.config(cursor="hand2")

        categories = database.get_distinct_categories()
        for category in categories:
            cat_style = "info" if self.current_category == category else "info-outline"
            cat_button = ttk.Button(self.category_buttons_frame, text=category, command=lambda c=category: self.on_category_selected(c), bootstyle=cat_style)
            cat_button.pack(fill=X, pady=3)
            cat_button.config(cursor="hand2")

    def on_category_selected(self, category):
        self.current_category = category
        self.display_categories()
        self.refresh_product_list()

    def clear_search(self):
        """Efface le contenu de la barre de recherche et réinitialise l'affichage"""
        self.search_entry.delete(0, "end")
        self.search_entry.config(foreground="grey")
        self.search_entry.insert(0, self.placeholder)
        self.clear_button.pack_forget()
        self.refresh_product_list()

    def on_search_focus_in(self, event):
        """Gère l'événement de focus sur la barre de recherche"""
        if self.search_entry.get() == self.placeholder:
            self.search_entry.delete(0, "end")
            self.search_entry.config(foreground="white")
        if self.search_entry.get():
            self.clear_button.pack(side=RIGHT, padx=10)

    def on_search_focus_out(self, event):
        """Gère l'événement de perte de focus de la barre de recherche"""
        if not self.search_entry.get():
            self.search_entry.insert(0, self.placeholder)
            self.search_entry.config(foreground="grey")
            self.clear_button.pack_forget()

    def on_search(self, event=None):
        """Gère l'événement de recherche"""
        search_text = self.search_entry.get()
        if search_text and search_text != self.placeholder:
            self.clear_button.pack(side=RIGHT, padx=10)
        else:
            self.clear_button.pack_forget()
        self.refresh_product_list()

    def refresh_product_list(self):
        for widget in self.products_frame.winfo_children():
            widget.destroy()
        self.selected_card = None

        search_query = self.search_entry.get() or None
        if search_query == self.placeholder:
            search_query = None
        category = self.current_category

        products = database.get_all_products(search_query, category)
        
        # Configure grid 
        num_columns = 4 # Adjust as needed
        for i in range(num_columns):
            self.products_frame.grid_columnconfigure(i, weight=1)

        for i, product in enumerate(products):
            p_id, p_name, p_q_ind, p_init_q, p_curr_q, p_alert, p_buy, p_sell, p_profit, p_img, p_fav, p_cat = product
            row, col = divmod(i, num_columns)

            # --- Product Card ---
            card = ttk.Frame(self.products_frame, style="secondary.TFrame", padding=15)
            card.grid(row=row, column=col, padx=10, pady=10, sticky="nsew")

            # --- Image ---
            if p_img and os.path.exists(p_img):
                try:
                    img = Image.open(p_img).resize((300, 300), Image.Resampling.LANCZOS)
                    ctk_img = ImageTk.PhotoImage(img)
                    img_label = ttk.Label(card, image=ctk_img, style="secondary.TLabel")
                    img_label.image = ctk_img
                except Exception:
                    img_label = ttk.Label(card, text="Image Invalide", style="secondary.Inverse.TLabel", anchor=CENTER)
            else:
                img_label = ttk.Label(card, text="Pas d'image", style="secondary.Inverse.TLabel", anchor=CENTER)
            img_label.pack(pady=(0, 10))

            # --- Info ---
            ttk.Label(card, text=p_name, font=('-size 14 -weight bold'), style="secondary.Inverse.TLabel").pack(fill=X, pady=(0, 2))
            ttk.Label(card, text=f"Catégorie: {p_cat}", font=('-size 10 -slant italic'), style="secondary.Inverse.TLabel").pack(fill=X, pady=(0, 5))
            
            # --- Price & Stock ---
            price_stock_frame = ttk.Frame(card, style="secondary.TFrame")
            price_stock_frame.pack(fill=X, pady=5)
            ttk.Label(price_stock_frame, text=f"{p_sell:.2f} FCFA", font=('-size 12 -weight bold'), style="success.Inverse.TLabel").pack(side=LEFT)
            ttk.Label(price_stock_frame, text=f"Stock: {p_curr_q}", style="secondary.Inverse.TLabel").pack(side=RIGHT)

            # --- Actions ---
            action_frame = ttk.Frame(card, style="secondary.TFrame")
            action_frame.pack(fill=X, pady=(10, 0))
            action_frame.grid_columnconfigure((0, 1, 2, 3), weight=1)

            ttk.Button(action_frame, text="Vendre", command=lambda p=product: self.on_sell_product(p), bootstyle="primary").grid(row=0, column=0, sticky=EW, padx=(0, 2))
            ttk.Button(action_frame, text="Entrée", command=lambda p=product: self.on_stock_in_product(p), bootstyle="info").grid(row=0, column=1, sticky=EW, padx=(2, 2))
            ttk.Button(action_frame, text="Panier", command=lambda p=product: self.on_pending_sale_click(p), bootstyle="success").grid(row=0, column=2, sticky=EW, padx=(2, 2))
            ttk.Button(action_frame, text="i", command=lambda p=product: self.show_product_info(p), bootstyle="secondary").grid(row=0, column=3, sticky=EW, padx=(2, 0))

            # --- Hover and Selection Effects ---
            
            all_widgets = card.winfo_children() + [card]
            for w in card.winfo_children():
                if isinstance(w, ttk.Frame):
                    all_widgets.extend(w.winfo_children())

            def on_enter(e, c=card):
                if c != self.selected_card:
                    c.config(style="primary.TFrame")

            def on_leave(e, c=card):
                if c != self.selected_card:
                    c.config(style="secondary.TFrame")

            def on_click(e, c=card):
                if self.selected_card and self.selected_card != c:
                    self.selected_card.config(style="secondary.TFrame")
                
                self.selected_card = c
                self.selected_card.config(style="success.TFrame")

            for widget in all_widgets:
                if not isinstance(widget, ttk.Button):
                    widget.bind("<Enter>", on_enter)
                    widget.bind("<Leave>", on_leave)
                    widget.bind("<Button-1>", on_click)
                    widget.config(cursor="hand2")

    def show_product_info(self, product):
        p_id, p_name, p_q_ind, p_init_q, p_curr_q, p_alert, p_buy, p_sell, _, p_img, p_fav, p_cat = product

        info_window = ttk.Toplevel(self)
        info_window.title(f"Détails de {p_name}")
        info_window.geometry("400x500")
        info_window.transient(self)
        info_window.grab_set()

        frame = ScrolledFrame(info_window, padding=15, autohide=True)
        frame.pack(fill=BOTH, expand=True)

        # Image
        if p_img and os.path.exists(p_img):
            try:
                img = Image.open(p_img).resize((250, 250), Image.Resampling.LANCZOS)
                ctk_img = ImageTk.PhotoImage(img)
                img_label = ttk.Label(frame, image=ctk_img)
                img_label.image = ctk_img
                img_label.pack(pady=10)
            except Exception as e:
                ttk.Label(frame, text=f"Image invalide:\n{e}").pack(pady=10)
        else:
            ttk.Label(frame, text="Pas d'image").pack(pady=10)

        # Calcul du bénéfice
        unit_buy_price = (p_buy / p_init_q) if p_init_q > 0 else 0
        potential_profit = (p_sell - unit_buy_price) * p_curr_q

        # Details
        details_frame = ttk.Frame(frame)
        details_frame.pack(fill=X)

        info_labels = {
            "Nom": p_name,
            "Catégorie": p_cat,
            "Indicateur de quantité": p_q_ind,
            "Quantité initiale": p_init_q,
            "Quantité actuelle": p_curr_q,
            "Seuil d'alerte": p_alert,
            "Prix d'achat (Total)": f"{p_buy:.2f} FCFA",
            "Prix de vente (Unitaire)": f"{p_sell:.2f} FCFA",
            "Bénéfice potentiel restant": f"{potential_profit:.2f} FCFA",
        }

        for label, value in info_labels.items():
            row_frame = ttk.Frame(details_frame)
            row_frame.pack(fill=X, pady=2)
            ttk.Label(row_frame, text=f"{label}:", font="-weight bold").pack(side=LEFT, anchor=W)
            ttk.Label(row_frame, text=value, wraplength=250).pack(side=RIGHT, anchor=E)

        ttk.Button(frame, text="Fermer", command=info_window.destroy, bootstyle="primary").pack(pady=20)

    def on_toggle_favorite(self, product_id, current_status):
        database.toggle_favorite_status(product_id, current_status)
        self.refresh_product_list()

    def on_pending_sale_click(self, product):
        p_id, p_name, _, _, p_curr_q, _, _, p_sell, _, _, _, _ = product
        in_cart_quantity = self.pending_sales.get(p_id, {"quantity": 0}).get("quantity", 0)
        if in_cart_quantity + 1 > p_curr_q:
            Messagebox.show_error(f"Vous ne pouvez pas ajouter plus de '{p_name}' au panier.", "Stock insuffisant", parent=self)
            return
        if p_id in self.pending_sales:
            self.pending_sales[p_id]["quantity"] += 1
        else:
            self.pending_sales[p_id] = {"quantity": 1, "name": p_name, "sell_price": p_sell}
        total_items = sum(item["quantity"] for item in self.pending_sales.values())
        self.pending_sales_button.config(text=f"Panier ({total_items})")

    def open_pending_sales_window(self):
        if not self.pending_sales:
            Messagebox.show_info("Le panier est actuellement vide.", "Panier vide", parent=self)
            return
        cart_window = ttk.Toplevel(self)
        cart_window.title("Panier")
        cart_window.geometry("600x450")
        cart_window.transient(self)
        cart_window.grab_set()

        frame = ttk.Frame(cart_window, padding=10)
        frame.pack(fill=BOTH, expand=True)
        
        cart_frame = ScrolledFrame(frame, autohide=True)
        cart_frame.pack(fill=BOTH, expand=True, pady=5)

        header_frame = ttk.Frame(cart_frame, bootstyle="secondary")
        header_frame.pack(fill=X, pady=(0,5))
        header_frame.grid_columnconfigure((0,1,2,3), weight=1)
        ttk.Label(header_frame, text="Produit", font=('-weight bold')).grid(row=0, column=0, padx=5, sticky=W)
        ttk.Label(header_frame, text="Quantité", font=('-weight bold')).grid(row=0, column=1, padx=5)
        ttk.Label(header_frame, text="Prix Unit.", font=('-weight bold')).grid(row=0, column=2, padx=5)
        ttk.Label(header_frame, text="Total", font=('-weight bold')).grid(row=0, column=3, padx=5, sticky=E)

        grand_total = 0
        for p_id, item in self.pending_sales.items():
            total_price = item["quantity"] * item["sell_price"]
            grand_total += total_price
            
            row_frame = ttk.Frame(cart_frame)
            row_frame.pack(fill=X, pady=2)
            row_frame.grid_columnconfigure((0,1,2,3), weight=1)

            ttk.Label(row_frame, text=item["name"]).grid(row=0, column=0, padx=5, sticky=W)
            ttk.Label(row_frame, text=item["quantity"]).grid(row=0, column=1, padx=5)
            ttk.Label(row_frame, text=f"{item['sell_price']:.2f} FCFA").grid(row=0, column=2, padx=5)
            ttk.Label(row_frame, text=f"{total_price:.2f} FCFA").grid(row=0, column=3, padx=5, sticky=E)
        
        total_label = ttk.Label(frame, text=f"Total général : {grand_total:.2f} FCFA", font=('-size 16 -weight bold'))
        total_label.pack(pady=10)
        
        button_frame = ttk.Frame(frame)
        button_frame.pack(fill=X, pady=10)
        button_frame.grid_columnconfigure((0,1,2), weight=1)
        
        ttk.Button(button_frame, text="Confirmer la vente", command=lambda w=cart_window: self.finalize_sale(w), bootstyle="success").grid(row=0, column=0, sticky=EW, padx=5)
        ttk.Button(button_frame, text="Vider le panier", command=lambda w=cart_window: self.clear_cart(w), bootstyle="danger").grid(row=0, column=1, sticky=EW, padx=5)
        ttk.Button(button_frame, text="Annuler", command=cart_window.destroy, bootstyle="secondary").grid(row=0, column=2, sticky=EW, padx=5)

    def finalize_sale(self, cart_window):
        if not self.pending_sales: return
        
        # Ouvrir la fenêtre de saisie des informations client
        self.open_client_info_window(cart_window)

    def open_client_info_window(self, cart_window):
        """Ouvre la fenêtre de saisie des informations client."""
        client_window = ttk.Toplevel(self)
        client_window.title("Informations Client")
        
        # Centrer la fenêtre
        win_width = 500
        win_height = 600
        screen_width = client_window.winfo_screenwidth()
        screen_height = client_window.winfo_screenheight()
        x = int((screen_width / 2) - (win_width / 2))
        y = int((screen_height / 2) - (win_height / 2))
        client_window.geometry(f'{win_width}x{win_height}+{x}+{y}')
        
        client_window.transient(self)
        client_window.grab_set()
        
        # Frame principal
        main_frame = ttk.Frame(client_window, padding=30)
        main_frame.pack(fill=BOTH, expand=True)
        
        # Titre
        ttk.Label(main_frame, text="Informations Client", font=('-size 18 -weight bold')).pack(pady=(0, 20))
        
        # Formulaire
        form_frame = ttk.Frame(main_frame)
        form_frame.pack(fill=X, expand=True)
        form_frame.grid_columnconfigure(1, weight=1)
        
        # Champs du formulaire
        fields = {}
        labels = ["Nom du client:", "Téléphone:", "Adresse:", "Méthode de paiement:"]
        
        for i, label_text in enumerate(labels):
            ttk.Label(form_frame, text=f"{label_text}", font=('-size 12')).grid(row=i, column=0, sticky=W, pady=10)
            
            if "Méthode" in label_text:
                # Menu déroulant pour le paiement
                fields['payment_method'] = ttk.Combobox(form_frame, values=['Espèce', 'Carte bancaire', 'Chèque', 'Virement'], font=('-size 12'))
                fields['payment_method'].grid(row=i, column=1, sticky=EW, padx=(15, 0))
                fields['payment_method'].set('Espèce')
            elif "Adresse" in label_text:
                # Text area pour l'adresse
                fields['client_address'] = ttk.Text(form_frame, height=4, font=('-size 12'))
                fields['client_address'].grid(row=i, column=1, sticky=EW, padx=(15, 0))
            else:
                entry = ttk.Entry(form_frame, font=('-size 12'))
                entry.grid(row=i, column=1, sticky=EW, padx=(15, 0))
                if "Nom" in label_text:
                    fields['client_name'] = entry
                elif "Téléphone" in label_text:
                    fields['client_phone'] = entry
        
        # Résumé de la commande
        summary_frame = ttk.Labelframe(main_frame, text="Résumé de la commande", bootstyle="info", padding=15)
        summary_frame.pack(fill=X, pady=20)
        
        total_amount = sum(item["quantity"] * item["sell_price"] for item in self.pending_sales.values())
        ttk.Label(summary_frame, text=f"Montant total: {total_amount:.2f} FCFA", font=('-size 14 -weight bold')).pack()
        
        # Boutons
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill=X, pady=(20, 0))
        button_frame.grid_columnconfigure(0, weight=1)
        button_frame.grid_columnconfigure(1, weight=1)
        
        def confirm_sale():
            client_name = fields['client_name'].get().strip()
            if not client_name:
                Messagebox.show_error("Le nom du client est obligatoire.", "Erreur", parent=client_window)
                return
            
            client_phone = fields['client_phone'].get().strip()
            client_address = fields['client_address'].get('1.0', 'end-1c').strip()
            payment_method = fields['payment_method'].get()
            
            # Créer la facture
            self.create_invoice(client_name, client_phone, client_address, total_amount, payment_method, cart_window, client_window)
        
        ttk.Button(button_frame, text="Confirmer et créer la facture", command=confirm_sale, bootstyle="success").grid(row=0, column=0, sticky=EW, padx=5)
        ttk.Button(button_frame, text="Annuler", command=client_window.destroy, bootstyle="secondary").grid(row=0, column=1, sticky=EW, padx=5)

    def create_invoice(self, client_name, client_phone, client_address, total_amount, payment_method, cart_window, client_window):
        """Crée la facture et enregistre les données."""
        try:
            # Enregistrer la facture
            invoice_id, invoice_number = database.record_invoice(client_name, client_phone, client_address, total_amount, payment_method)
            
            # Enregistrer les éléments de la facture et traiter la vente
            low_stock_alerts = []
            for p_id, item in self.pending_sales.items():
                quantity = item["quantity"]
                unit_price = item["sell_price"]
                total_price = quantity * unit_price
                
                # Enregistrer l'élément de facture
                database.record_invoice_item(invoice_id, p_id, quantity, unit_price, total_price)
                
                # Traiter la vente (même logique qu'avant)
                database.update_product_quantity(p_id, -quantity)
                database.record_stock_movement(p_id, 'sortie', -quantity)
                database.record_sale(p_id, quantity, total_price)

                # Vérifier les alertes de stock
                product_data = database.get_product_by_id(p_id)
                if product_data:
                    current_quantity = product_data[4]
                    alert_threshold = product_data[5]
                    if current_quantity <= alert_threshold:
                        alert_message = f"- {product_data[1]} (Restant: {current_quantity}, Seuil: {alert_threshold})"
                        low_stock_alerts.append(alert_message)
            
            # Fermer les fenêtres
            client_window.destroy()
            self.clear_cart(cart_window, confirm=False)
            
            # Afficher les messages de succès
            Messagebox.show_info(f"La facture {invoice_number} a été créée avec succès.", "Facture créée", parent=self)
            
            if low_stock_alerts:
                alert_summary = "\n".join(low_stock_alerts)
                Messagebox.show_warning(
                    title="Alerte de stock bas",
                    message=f"Les produits suivants ont atteint leur seuil d'alerte :\n\n{alert_summary}",
                    parent=self
                )
            
            # Proposer d'imprimer la facture
            try:
                response = Messagebox.show_question(f"Voulez-vous imprimer la facture {invoice_number}?", "Impression", parent=self)
                # Gérer différents types de réponses
                if response == "Yes" or response == True or str(response).lower() in ["yes", "oui", "true"]:
                    # Utiliser after() pour ouvrir l'éditeur après la fermeture du Messagebox
                    self.after(100, lambda: self.print_invoice(invoice_id))
            except Exception as e:
                print(f"Erreur lors de la demande d'impression: {e}")
                # Forcer l'impression en cas d'erreur
                self.after(100, lambda: self.print_invoice(invoice_id))
            
            # Rafraîchir les données
            self.refresh_product_list()
            self.display_dashboard_data()
            
        except Exception as e:
            Messagebox.show_error(f"Erreur lors de la création de la facture: {str(e)}", "Erreur", parent=client_window)

    def print_invoice(self, invoice_id):
        """Ouvre l'éditeur de facture pour modification avant impression."""
        try:
            # Récupérer les données de la facture
            invoice = database.get_invoice_by_id(invoice_id)
            if not invoice:
                Messagebox.show_error("Facture non trouvée.", "Erreur", parent=self)
                return
            
            # Récupérer les éléments de la facture
            invoice_items = database.get_invoice_items(invoice_id)
            
            # 🎯 OUVERTURE DE L'EDITEUR POUR IMPRESSION HTML
            print(f"📄 Ouverture de l'éditeur pour la facture: {invoice[1]}")
            self.open_invoice_editor(invoice, invoice_items)
            
        except Exception as e:
            print(f"❌ Erreur d'ouverture de l'éditeur: {e}")
            Messagebox.show_error(f"Erreur lors de l'ouverture de l'éditeur: {str(e)}", "Erreur", parent=self)



    def open_invoice_editor(self, invoice, invoice_items):
        """Ouvre un éditeur pour modifier la facture avant impression."""
        editor_window = ttk.Toplevel(self)
        editor_window.title(f"Édition de la facture {invoice[1]}")
        editor_window.geometry("1600x1200")
        editor_window.transient(self)
        editor_window.grab_set()
        
        # Cadre principal
        main_frame = ttk.Frame(editor_window)
        main_frame.pack(fill=BOTH, expand=True, padx=10, pady=10)
        
        # Variables pour les informations d'entreprise (accessibles dans toute la fonction)
        company_name_var = ttk.StringVar(value="GLOBAL-IT")
        invoice_title_var = ttk.StringVar(value="FACTURE")
        company_address_var = ttk.StringVar(value="VENTE D'EQUIPEMENTS & SOLUTIONS INFORMATIQUES\nBangui, RCA\nBenzvi, Rue de l'Église Christianisme")
        company_contact_var = ttk.StringVar(value="Tél: +236 72 52 38 40 | Email: info@global-it.ca")
        
        # En-tête avec logo
        header_frame = ttk.Frame(main_frame)
        header_frame.pack(fill=X, pady=(0, 10))
        
        # Variable pour stocker le chemin du logo
        current_logo_path = ttk.StringVar(value="logo/LOGO Global -it.png")
        logo_label = None
        
        def load_logo(logo_path=None):
            """Charge et affiche le logo"""
            nonlocal logo_label
            if logo_label:
                logo_label.destroy()
            
            if not logo_path:
                logo_path = current_logo_path.get()
            
            try:
                if os.path.exists(logo_path):
                    logo_img = Image.open(logo_path)
                    logo_img = logo_img.resize((100, 50), Image.Resampling.LANCZOS)
                    logo_photo = ImageTk.PhotoImage(logo_img)
                    logo_label = ttk.Label(header_frame, image=logo_photo, cursor="hand2")
                    logo_label.image = logo_photo
                    logo_label.pack(side=LEFT, padx=(0, 20))
                    
                    # Ajouter l'événement de clic
                    logo_label.bind("<Button-1>", lambda e: change_logo())
                    
                    # Ajouter un tooltip
                    from idlelib.tooltip import Hovertip
                    Hovertip(logo_label, "Cliquez pour changer le logo")
                    
                    current_logo_path.set(logo_path)
            except Exception as e:
                # Si le logo par défaut échoue, créer un label vide clickable
                logo_label = ttk.Label(header_frame, text="📷", font=("Arial", 24), cursor="hand2")
                logo_label.pack(side=LEFT, padx=(0, 20))
                logo_label.bind("<Button-1>", lambda e: change_logo())
                from idlelib.tooltip import Hovertip
                Hovertip(logo_label, "Cliquez pour ajouter un logo")
        
        def change_logo():
            """Ouvre un dialogue pour choisir un nouveau logo"""
            from tkinter import filedialog
            
            filetypes = [
                ("Images", "*.png *.jpg *.jpeg *.gif *.bmp *.ico"),
                ("Tous les fichiers", "*.*")
            ]
            
            new_logo_path = filedialog.askopenfilename(
                title="Choisir un logo",
                filetypes=filetypes,
                initialdir="logo/"
            )
            
            if new_logo_path:
                load_logo(new_logo_path)
        
        # Charger le logo initial
        load_logo()
        
        # Informations de l'entreprise (modifiables)
        company_frame = ttk.LabelFrame(main_frame, text="Informations de l'entreprise")
        company_frame.pack(fill=X, pady=(0, 10), padx=10)
        
        # Nom de l'entreprise
        ttk.Label(company_frame, text="Nom de l'entreprise:").grid(row=0, column=0, sticky=W, padx=(0, 5))
        company_name_entry = ttk.Entry(company_frame, textvariable=company_name_var, width=30)
        company_name_entry.grid(row=0, column=1, sticky=W, padx=(0, 20))
        
        # Titre de la facture
        ttk.Label(company_frame, text="Titre de la facture:").grid(row=0, column=2, sticky=W, padx=(0, 5))
        invoice_title_entry = ttk.Entry(company_frame, textvariable=invoice_title_var, width=20)
        invoice_title_entry.grid(row=0, column=3, sticky=W)
        
        # Adresse de l'entreprise
        ttk.Label(company_frame, text="Adresse:").grid(row=1, column=0, sticky=W, padx=(0, 5))
        company_address_entry = ttk.Text(company_frame, width=40, height=3)
        company_address_entry.insert("1.0", company_address_var.get())
        company_address_entry.grid(row=1, column=1, sticky=W, padx=(0, 20), pady=5)
        
        # Contact de l'entreprise
        ttk.Label(company_frame, text="Contact:").grid(row=1, column=2, sticky=W, padx=(0, 5))
        company_contact_entry = ttk.Text(company_frame, width=40, height=2)
        company_contact_entry.insert("1.0", company_contact_var.get())
        company_contact_entry.grid(row=1, column=3, sticky=W, pady=5)
        
        # Informations de la facture (modifiables)
        info_frame = ttk.LabelFrame(main_frame, text="Informations de la facture")
        info_frame.pack(fill=X, pady=(0, 10), padx=10)
        
        # Numéro de facture
        ttk.Label(info_frame, text="N° Facture:").grid(row=0, column=0, sticky=W, padx=(0, 5))
        invoice_number_var = ttk.StringVar(value=invoice[1])
        invoice_number_entry = ttk.Entry(info_frame, textvariable=invoice_number_var, width=20)
        invoice_number_entry.grid(row=0, column=1, sticky=W, padx=(0, 20))
        
        # Date
        ttk.Label(info_frame, text="Date:").grid(row=0, column=2, sticky=W, padx=(0, 5))
        from datetime import datetime
        formatted_date = datetime.fromisoformat(invoice[6]).strftime('%d/%m/%Y %H:%M')
        date_var = ttk.StringVar(value=formatted_date)
        date_entry = ttk.Entry(info_frame, textvariable=date_var, width=20)
        date_entry.grid(row=0, column=3, sticky=W)
        
        # Informations client (modifiables)
        client_frame = ttk.LabelFrame(main_frame, text="Informations client")
        client_frame.pack(fill=X, pady=(0, 10), padx=10)
        
        # Nom du client
        ttk.Label(client_frame, text="Nom:").grid(row=0, column=0, sticky=W, padx=(0, 5))
        client_name_var = ttk.StringVar(value=invoice[2])
        client_name_entry = ttk.Entry(client_frame, textvariable=client_name_var, width=30)
        client_name_entry.grid(row=0, column=1, sticky=W, padx=(0, 20))
        
        # Téléphone
        ttk.Label(client_frame, text="Téléphone:").grid(row=0, column=2, sticky=W, padx=(0, 5))
        client_phone_var = ttk.StringVar(value=invoice[3] or "")
        client_phone_entry = ttk.Entry(client_frame, textvariable=client_phone_var, width=20)
        client_phone_entry.grid(row=0, column=3, sticky=W)
        
        # Adresse
        ttk.Label(client_frame, text="Adresse:").grid(row=1, column=0, sticky=W, padx=(0, 5), pady=(5, 0))
        client_address_var = ttk.StringVar(value=invoice[4] or "")
        client_address_entry = ttk.Entry(client_frame, textvariable=client_address_var, width=50)
        client_address_entry.grid(row=1, column=1, columnspan=3, sticky=W, pady=(5, 0))
        
        # Mode de paiement
        ttk.Label(client_frame, text="Paiement:").grid(row=2, column=0, sticky=W, padx=(0, 5), pady=(5, 0))
        payment_var = ttk.StringVar(value=invoice[7])
        payment_combo = ttk.Combobox(client_frame, textvariable=payment_var, values=["Espèce", "Carte", "Chèque", "Virement"], width=15, state="readonly")
        payment_combo.grid(row=2, column=1, sticky=W, pady=(5, 0))
        
        # Table des produits
        products_frame = ttk.LabelFrame(main_frame, text="Détails des produits")
        products_frame.pack(fill=BOTH, expand=True, pady=(0, 10), padx=10)
        
        # Treeview pour les produits
        columns = ("produit", "quantite", "prix_unitaire", "total")
        products_tree = ttk.Treeview(products_frame, columns=columns, show="headings", height=10)
        
        products_tree.heading("produit", text="Produit")
        products_tree.heading("quantite", text="Quantité")
        products_tree.heading("prix_unitaire", text="Prix U. (FCFA)")
        products_tree.heading("total", text="Total (FCFA)")
        
        products_tree.column("produit", width=300)
        products_tree.column("quantite", width=80, anchor=CENTER)
        products_tree.column("prix_unitaire", width=100, anchor=E)
        products_tree.column("total", width=100, anchor=E)
        
        # Scrollbar
        scrollbar = ttk.Scrollbar(products_frame, orient=VERTICAL, command=products_tree.yview)
        products_tree.configure(yscrollcommand=scrollbar.set)
        
        products_tree.grid(row=0, column=0, sticky=(N, S, E, W))
        scrollbar.grid(row=0, column=1, sticky=(N, S))
        
        # Double-clic pour éditer rapidement
        def on_double_click(event):
            region = products_tree.identify_region(event.x, event.y)
            if region == "cell":
                column = products_tree.identify_column(event.x)
                if column in ("#2", "#3"):  # Quantité ou Prix
                    edit_product()
        
        products_tree.bind("<Double-1>", on_double_click)
        
        # Configuration du redimensionnement
        products_frame.grid_columnconfigure(0, weight=1)
        products_frame.grid_rowconfigure(0, weight=1)
        
        # Remplir la table avec les produits
        for item in invoice_items:
            item_id, item_invoice_id, product_id, quantity, unit_price, total_price, product_name = item
            products_tree.insert("", END, values=(product_name, quantity, f"{unit_price:.2f}", f"{total_price:.2f}"))
        
        # Fonction pour recalculer le total
        def recalculate_total():
            total = 0.0
            for item in products_tree.get_children():
                values = products_tree.item(item)['values']
                if len(values) >= 4:
                    total += float(values[3])
            
            # Ajouter la main d'oeuvre
            try:
                labor = float(labor_var.get())
                total += labor
            except ValueError:
                labor = 0
            
            # Calculer la TVA
            try:
                tva_rate = float(tva_var.get())
                tva_amount = total * (tva_rate / 100)
                total += tva_amount
            except ValueError:
                tva_rate = 0
            
            total_var.set(f"{total:.2f}")
        
        # Fonction pour ajouter un produit
        def add_product():
            # Créer une fenêtre pour sélectionner un produit
            add_window = ttk.Toplevel(editor_window)
            add_window.title("Ajouter un produit")
            add_window.geometry("600x500")
            add_window.transient(editor_window)
            add_window.grab_set()
            
            # Liste des produits disponibles
            products = database.get_all_products()
            
            ttk.Label(add_window, text="Sélectionner un produit:").pack(pady=10)
            
            # Treeview pour les produits
            prod_columns = ("nom", "prix")
            prod_tree = ttk.Treeview(add_window, columns=prod_columns, show="headings", height=10)
            prod_tree.heading("nom", text="Produit")
            prod_tree.heading("prix", text="Prix (FCFA)")
            prod_tree.column("nom", width=200)
            prod_tree.column("prix", width=100, anchor=E)
            prod_tree.pack(pady=10, padx=10, fill=BOTH, expand=True)
            
            # Remplir avec les produits
            for prod in products:
                prod_id = prod[0]      # ID du produit
                prod_name = prod[1]      # Nom du produit
                prod_price = prod[6]     # Prix de vente (sell_price)
                prod_tree.insert("", END, values=(prod_name, f"{prod_price:.2f}"))
            
            # Quantité
            qty_frame = ttk.Frame(add_window)
            qty_frame.pack(pady=10)
            ttk.Label(qty_frame, text="Quantité:").pack(side=LEFT, padx=(0, 10))
            qty_var = ttk.StringVar(value="1")
            qty_entry = ttk.Entry(qty_frame, textvariable=qty_var, width=10)
            qty_entry.pack(side=LEFT)
            
            def validate_add():
                selected = prod_tree.selection()
                if not selected:
                    Messagebox.show_warning("Veuillez sélectionner un produit", parent=add_window)
                    return
                
                try:
                    qty = float(qty_var.get())
                    if qty <= 0:
                        raise ValueError("Quantité invalide")
                    
                    # Récupérer les infos du produit
                    prod_values = prod_tree.item(selected[0])['values']
                    prod_name = prod_values[0]
                    prod_price = float(prod_values[1])
                    total = prod_price * qty
                    
                    # Ajouter à la table principale
                    products_tree.insert("", END, values=(prod_name, qty, f"{prod_price:.2f}", f"{total:.2f}"))
                    
                    # Recalculer le total
                    recalculate_total()
                    add_window.destroy()
                    
                except ValueError as e:
                    Messagebox.show_error(f"Erreur: {e}", parent=add_window)
            
            # Boutons
            btn_frame = ttk.Frame(add_window)
            btn_frame.pack(pady=10)
            ttk.Button(btn_frame, text="Ajouter", command=validate_add, bootstyle="success").pack(side=LEFT, padx=5)
            ttk.Button(btn_frame, text="Annuler", command=add_window.destroy, bootstyle="secondary").pack(side=LEFT, padx=5)
        
        # Fonction pour modifier un produit
        def edit_product():
            selected = products_tree.selection()
            if not selected:
                Messagebox.show_warning("Veuillez sélectionner un produit à modifier", parent=editor_window)
                return
            
            # Récupérer les valeurs actuelles
            values = products_tree.item(selected[0])['values']
            if len(values) < 4:
                return
            
            # Créer une fenêtre de modification
            edit_window = ttk.Toplevel(editor_window)
            edit_window.title("Modifier le produit")
            edit_window.geometry("400x300")
            edit_window.transient(editor_window)
            edit_window.grab_set()
            
            # Nom du produit (non modifiable)
            ttk.Label(edit_window, text=f"Produit: {values[0]}").pack(pady=10)
            
            # Quantité
            qty_frame = ttk.Frame(edit_window)
            qty_frame.pack(pady=10)
            ttk.Label(qty_frame, text="Nouvelle quantité:").pack(side=LEFT, padx=(0, 10))
            qty_var = ttk.StringVar(value=str(values[1]))
            qty_entry = ttk.Entry(qty_frame, textvariable=qty_var, width=15)
            qty_entry.pack(side=LEFT)
            
            # Prix unitaire
            price_frame = ttk.Frame(edit_window)
            price_frame.pack(pady=10)
            ttk.Label(price_frame, text="Nouveau prix unitaire:").pack(side=LEFT, padx=(0, 10))
            price_var = ttk.StringVar(value=str(values[2]))
            price_entry = ttk.Entry(price_frame, textvariable=price_var, width=15)
            price_entry.pack(side=LEFT)
            
            def validate_edit():
                try:
                    new_qty = float(qty_var.get())
                    new_price = float(price_var.get())
                    
                    if new_qty <= 0 or new_price < 0:
                        raise ValueError("Valeurs invalides")
                    
                    new_total = new_qty * new_price
                    
                    # Mettre à jour la ligne
                    products_tree.item(selected[0], values=(values[0], new_qty, f"{new_price:.2f}", f"{new_total:.2f}"))
                    
                    # Recalculer le total
                    recalculate_total()
                    edit_window.destroy()
                    
                except ValueError as e:
                    Messagebox.show_error(f"Erreur: {e}", parent=edit_window)
            
            # Boutons
            btn_frame = ttk.Frame(edit_window)
            btn_frame.pack(pady=10)
            ttk.Button(btn_frame, text="Modifier", command=validate_edit, bootstyle="success").pack(side=LEFT, padx=5)
            ttk.Button(btn_frame, text="Annuler", command=edit_window.destroy, bootstyle="secondary").pack(side=LEFT, padx=5)
        
        # Fonction pour supprimer un produit
        def delete_product():
            selected = products_tree.selection()
            if not selected:
                Messagebox.show_warning("Veuillez sélectionner un produit à supprimer", parent=editor_window)
                return
            
            if Messagebox.yesno("Êtes-vous sûr de vouloir supprimer ce produit?", parent=editor_window) == "Yes":
                products_tree.delete(selected[0])
                recalculate_total()
        
        # Boutons de gestion des produits
        products_btn_frame = ttk.Frame(products_frame)
        products_btn_frame.grid(row=1, column=0, columnspan=2, pady=(10, 0))
        
        ttk.Button(products_btn_frame, text="➕ Ajouter", command=add_product, bootstyle="success").pack(side=LEFT, padx=5)
        ttk.Button(products_btn_frame, text="✏️ Modifier", command=edit_product, bootstyle="warning").pack(side=LEFT, padx=5)
        ttk.Button(products_btn_frame, text="🗑️ Supprimer", command=delete_product, bootstyle="danger").pack(side=LEFT, padx=5)
        

        
        # TVA et Main d'oeuvre frame
        additional_frame = ttk.Frame(main_frame)
        additional_frame.pack(fill=X, pady=(0, 10), padx=10)
        
        # TVA
        ttk.Label(additional_frame, text="TVA (%):").grid(row=0, column=0, sticky=W, padx=(0, 5))
        tva_var = ttk.StringVar(value="0")
        tva_entry = ttk.Entry(additional_frame, textvariable=tva_var, width=10)
        tva_entry.grid(row=0, column=1, sticky=W, padx=(0, 20))
        
        # Main d'oeuvre
        ttk.Label(additional_frame, text="Main d'oeuvre (FCFA):").grid(row=0, column=2, sticky=W, padx=(0, 5))
        labor_var = ttk.StringVar(value="0")
        labor_entry = ttk.Entry(additional_frame, textvariable=labor_var, width=15)
        labor_entry.grid(row=0, column=3, sticky=W)
        
        # Ajouter des gestionnaires d'événements pour recalculer automatiquement
        tva_var.trace_add("write", lambda *args: recalculate_total())
        labor_var.trace_add("write", lambda *args: recalculate_total())
        
        # Total
        total_frame = ttk.Frame(main_frame)
        total_frame.pack(fill=X, pady=(0, 10))
        
        ttk.Label(total_frame, text="TOTAL GENERAL:", font=("Arial", 12, "bold")).pack(side=LEFT)
        total_var = ttk.StringVar(value=f"{invoice[5]:.2f}")
        total_entry = ttk.Entry(total_frame, textvariable=total_var, font=("Arial", 12, "bold"), width=15, state="readonly")
        total_entry.pack(side=RIGHT, padx=(10, 0))
        
        # Boutons d'action
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill=X)
        
        # Ajouter des raccourcis clavier
        editor_window.bind("<Control-p>", lambda e: on_print())  # Ctrl+P pour imprimer
        editor_window.bind("<Control-w>", lambda e: on_cancel())  # Ctrl+W pour fermer
        editor_window.bind("<Escape>", lambda e: on_cancel())  # Échap pour fermer
        
        def on_print():
            # Vérifier qu'il y a au moins un produit
            if not products_tree.get_children():
                Messagebox.show_error("La facture doit contenir au moins un produit", "Erreur", parent=editor_window)
                return
            
            # Récupérer les valeurs des champs d'entreprise
            company_address_text = company_address_entry.get("1.0", "end-1c").replace("\n", "<br>")
            company_contact_text = company_contact_entry.get("1.0", "end-1c").replace("\n", "<br>")
            
            # Générer le contenu modifié
            modified_content = self.generate_modified_invoice_content(
                invoice_number_var.get(), date_var.get(), client_name_var.get(),
                client_phone_var.get(), client_address_var.get(), payment_var.get(),
                products_tree, float(total_var.get()),
                company_name_var.get(), invoice_title_var.get(),
                company_address_text, company_contact_text,
                tva_var.get(), labor_var.get(), current_logo_path.get()
            )
            
            # Sauvegarder dans un fichier temporaire
            invoice_filename = f"facture_{invoice_number_var.get()}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.html"
            
            try:
                with open(invoice_filename, 'w', encoding='utf-8') as f:
                    f.write(modified_content)
                
                # Créer une boîte de dialogue personnalisée avec trois options
                choice_window = ttk.Toplevel(editor_window)
                choice_window.title("Choix du format d'impression")
                choice_window.geometry("500x300")
                choice_window.transient(editor_window)
                choice_window.grab_set()
                
                # Centrer la fenêtre
                choice_window.update_idletasks()
                x = (choice_window.winfo_screenwidth() - choice_window.winfo_width()) // 2
                y = (choice_window.winfo_screenheight() - choice_window.winfo_height()) // 2
                choice_window.geometry(f"+{x}+{y}")
                
                # Message
                ttk.Label(choice_window, text="Choisissez le format de sortie:", font=("Arial", 12, "bold")).pack(pady=20)
                
                # Boutons
                button_frame = ttk.Frame(choice_window)
                button_frame.pack(pady=20)
                
                def on_html():
                    nonlocal invoice_filename, modified_content, choice_window, invoice_number_var, date_var, client_name_var, client_phone_var, client_address_var, payment_var, products_tree, total_var, company_name_var, invoice_title_var, company_address_entry, company_contact_entry, tva_var, labor_var
                    try:
                        # 🎯 CORRECTION: Extraire les données AVANT de détruire la fenêtre
                        print("\n🚀 GÉNÉRATION HTML DÉMARRÉE")
                        
                        # Récupérer toutes les données de la facture
                        invoice_num = invoice_number_var.get()
                        invoice_date = date_var.get()
                        client_name = client_name_var.get()
                        client_phone = client_phone_var.get()
                        client_address = client_address_var.get()
                        payment_method = payment_var.get()
                        total_amount = float(total_var.get())
                        tva_rate = tva_var.get()
                        labor_cost = labor_var.get()
                        
                        print(f"Facture HTML: {invoice_num}")
                        print(f"Client: {client_name}")
                        print(f"Total: {total_amount}")
                        
                        # 🔥 CORRECTION CRITIQUE: Extraire les données du TreeView AVANT destruction
                        products_data = []
                        
                        # Récupérer l'ID de la facture depuis la base de données
                        invoice = None
                        try:
                            # Récupérer l'ID depuis le numéro de facture via la base de données
                            import database
                            all_invoices = database.get_all_invoices()
                            invoice = None
                            for inv in all_invoices:
                                if inv[1] == invoice_num:  # inv[1] est le numéro de facture
                                    invoice = inv
                                    break
                        except Exception as db_lookup_error:
                            print(f"⚠️ Erreur récupération facture: {db_lookup_error}")
                        try:
                            # Vérifier qu'il y a au moins un produit
                            if not products_tree.get_children():
                                Messagebox.show_error("La facture doit contenir au moins un produit", "Erreur", parent=choice_window)
                                return
                            
                            # Récupérer tous les éléments du TreeView
                            for item in products_tree.get_children():
                                values = products_tree.item(item)['values']
                                if values and len(values) >= 4:  # S'assurer qu'on a assez de colonnes
                                    products_data.append({
                                        'product': values[0],
                                        'quantity': values[1],
                                        'price': values[2],
                                        'total': values[3]
                                    })
                            print(f"✅ {len(products_data)} produits extraits du TreeView")
                        except Exception as extract_error:
                            print(f"⚠️ Erreur extraction TreeView: {extract_error}")
                            # En cas d'erreur, essayer de récupérer depuis la base de données
                            try:
                                invoice_id = invoice[0] if invoice else None
                                if invoice_id:
                                    from database import get_invoice_items
                                    items = get_invoice_items(invoice_id)
                                    products_data = []
                                    for item in items:
                                        products_data.append({
                                            'product': item[2],  # Nom du produit
                                            'quantity': item[3],  # Quantité
                                            'price': item[4],    # Prix unitaire
                                            'total': item[5]     # Total
                                        })
                                    print(f"✅ {len(products_data)} produits récupérés depuis la base de données")
                            except Exception as db_error:
                                print(f"❌ Erreur récupération DB: {db_error}")
                                Messagebox.show_error("Impossible de récupérer les produits", "Erreur", parent=choice_window)
                                return
                        
                        # Créer un TreeView temporaire avec les données extraites
                        import tkinter as tk
                        temp_window = tk.Toplevel()
                        temp_window.withdraw()  # Cacher la fenêtre temporaire
                        
                        temp_tree = ttk.Treeview(temp_window, columns=("Produit", "Quantité", "Prix", "Total"), show="headings", height=5)
                        for product in products_data:
                            temp_tree.insert("", "end", values=(
                                product['product'],
                                product['quantity'],
                                product['price'],
                                product['total']
                            ))
                        
                        print(f"✅ TreeView temporaire créé avec {len(products_data)} éléments")
                        
                        # Générer le contenu modifié avec le TreeView temporaire
                        modified_content = self.generate_modified_invoice_content(
                            invoice_num, invoice_date, client_name,
                            client_phone, client_address, payment_method,
                            temp_tree, total_amount,
                            company_name_var.get(), invoice_title_var.get(),
                            company_address_entry.get("1.0", "end-1c"), company_contact_entry.get("1.0", "end-1c"),
                            tva_rate, labor_cost, current_logo_path.get()
                        )
                        
                        # Détruire la fenêtre temporaire
                        temp_window.destroy()
                        
                        # Sauvegarder dans un fichier temporaire
                        invoice_filename = f"facture_{invoice_num}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.html"
                        
                        try:
                            with open(invoice_filename, 'w', encoding='utf-8') as f:
                                f.write(modified_content)
                            
                            # Option pour imprimer directement ou ouvrir
                            result = Messagebox.yesno(
                                "Voulez-vous imprimer directement la facture?\n\nOui = Imprimer directement\nNon = Ouvrir pour visualiser avant impression",
                                "Confirmation d'impression",
                                parent=choice_window
                            )
                            
                            if result == "Yes":
                                # Impression directe via le navigateur
                                import subprocess
                                import webbrowser
                                
                                # Créer une version imprimable
                                print_filename = f"print_{invoice_filename}"
                                print_content = modified_content.replace('window.print()', 'window.onload = function() { window.print(); window.close(); }')
                                
                                with open(print_filename, 'w', encoding='utf-8') as f:
                                    f.write(print_content)
                                
                                # Ouvrir dans le navigateur avec l'impression automatique
                                webbrowser.open(f'file://{os.path.abspath(print_filename)}')
                                # Détruire les fenêtres
                                choice_window.destroy()
                                editor_window.destroy()
                            else:
                                # Ouvrir pour visualiser
                                choice_window.destroy()
                                editor_window.destroy()
                                if os.name == 'nt': 
                                    os.startfile(invoice_filename)
                                else:
                                    import subprocess
                                    opener = "open" if sys.platform == "darwin" else "xdg-open"
                                    subprocess.call([opener, invoice_filename])
                            
                        except Exception as e:
                            Messagebox.show_error(f"Erreur lors de l'impression de la facture: {str(e)}", "Erreur", parent=choice_window)
                            
                    except Exception as e:
                        import traceback
                        error_details = traceback.format_exc()
                        print(f"❌ ERREUR IMPRESSION HTML: {e}")
                        print(f"Détails: {error_details}")
                        error_msg = f"Erreur lors de l'impression HTML:\n\n{str(e)}\n\nDétails:\n{error_details[-500:]}"
                        Messagebox.show_error(error_msg, "Erreur HTML")
                
                def on_word():
                    nonlocal invoice_number_var, date_var, client_name_var, client_phone_var, client_address_var, payment_var, products_tree, total_var, company_name_var, invoice_title_var, company_address_entry, company_contact_entry, tva_var, labor_var
                    try:
                        # 🎯 CORRECTION: Extraire les données AVANT de détruire la fenêtre
                        print("\n🚀 GÉNÉRATION WORD DÉMARRÉE")
                        
                        # Récupérer les données de la facture
                        invoice_num = invoice_number_var.get()
                        invoice_date = date_var.get()
                        client_name = client_name_var.get()
                        client_phone = client_phone_var.get()
                        client_address = client_address_var.get()
                        payment_method = payment_var.get()
                        total_amount = float(total_var.get())
                        tva_rate = tva_var.get()
                        labor_cost = labor_var.get()
                        
                        # Récupérer les données de l'entreprise
                        company_name = company_name_var.get()
                        invoice_title = invoice_title_var.get()
                        company_address = company_address_entry.get("1.0", "end-1c")
                        company_contact = company_contact_entry.get("1.0", "end-1c")
                        
                        print(f"Facture: {invoice_num}")
                        print(f"Client: {client_name}")
                        print(f"Total: {total_amount}")
                        
                        # 🔥 CORRECTION CRITIQUE: Extraire les données du TreeView AVANT destruction
                        products_data = []
                        try:
                            # Récupérer tous les éléments du TreeView
                            for item in products_tree.get_children():
                                values = products_tree.item(item)['values']
                                if values and len(values) >= 4:  # S'assurer qu'on a assez de colonnes
                                    products_data.append({
                                        'product': values[0],
                                        'quantity': values[1],
                                        'price': values[2],
                                        'total': values[3]
                                    })
                            print(f"✅ {len(products_data)} produits extraits du TreeView")
                        except Exception as extract_error:
                            print(f"⚠️ Erreur extraction TreeView: {extract_error}")
                            # En cas d'erreur, essayer de récupérer depuis la base de données
                            try:
                                invoice_id = invoice[0] if invoice else None
                                if invoice_id:
                                    from database import get_invoice_items
                                    items = get_invoice_items(invoice_id)
                                    products_data = []
                                    for item in items:
                                        products_data.append({
                                            'product': item[2],  # Nom du produit
                                            'quantity': item[3],  # Quantité
                                            'price': item[4],    # Prix unitaire
                                            'total': item[5]       # Total
                                        })
                                    print(f"✅ {len(products_data)} produits récupérés depuis la base de données")
                            except Exception as db_error:
                                print(f"❌ Erreur récupération DB: {db_error}")
                                products_data = []  # Liste vide en dernier recours
                        
                        # Détruire la fenêtre APRÈS avoir extrait les données
                        choice_window.destroy()
                        print("✅ Fenêtre fermée")
                        
                        # Créer un TreeView temporaire avec les données extraites
                        import tkinter as tk
                        from tkinter import ttk
                        
                        # Fenêtre temporaire cachée
                        temp_window = tk.Tk()
                        temp_window.withdraw()
                        
                        # Créer un TreeView temporaire
                        temp_tree = ttk.Treeview(temp_window, columns=('product', 'quantity', 'price', 'total'), show='headings')
                        
                        # Remplir avec les données extraites
                        for product in products_data:
                            temp_tree.insert('', 'end', values=(
                                product['product'],
                                product['quantity'],
                                product['price'],
                                product['total']
                            ))
                        
                        print(f"✅ TreeView temporaire créé avec {len(products_data)} éléments")
                        
                        # Générer le document Word avec le TreeView temporaire
                        word_filename = self.generate_word_invoice(
                            invoice_num, invoice_date, client_name,
                            client_phone, client_address, payment_method,
                            temp_tree, total_amount,
                            company_name, invoice_title, company_address, company_contact,
                            tva_rate, labor_cost
                        )
                        
                        # Nettoyer la fenêtre temporaire
                        temp_window.destroy()
                        
                        if word_filename:
                            print(f"✅ Document Word créé: {word_filename}")
                            # Ouvrir le document Word
                            if os.name == 'nt': 
                                os.startfile(word_filename)
                            else:
                                import subprocess
                                opener = "open" if sys.platform == "darwin" else "xdg-open"
                                subprocess.call([opener, word_filename])
                                print("✅ Document Word ouvert")
                            
                            # Détruire les fenêtres
                            choice_window.destroy()
                            editor_window.destroy()
                        else:
                            print("❌ Échec de la création du document Word")
                            
                    except Exception as e:
                        print(f"\n❌ ERREUR DANS on_word:")
                        print(f"Type: {type(e).__name__}")
                        print(f"Message: {str(e)}")
                        print("📋 TRACEBACK:")
                        import traceback
                        traceback.print_exc()
                        
                        # Essayer de fermer la fenêtre en cas d'erreur
                        try:
                            choice_window.destroy()
                        except:
                            pass
                            
                        error_msg = f"Erreur lors de la génération Word:\n\n{str(e)}\n\nDétails:\n{traceback.format_exc()[-500:]}"
                        from ttkbootstrap import Messagebox
                        Messagebox.show_error(error_msg, "Erreur Word")
                
                def on_cancel():
                    choice_window.destroy()
                    # Ouvrir pour visualiser HTML
                    if os.name == 'nt': 
                        os.startfile(invoice_filename)
                    else:
                        import subprocess
                        opener = "open" if sys.platform == "darwin" else "xdg-open"
                        subprocess.call([opener, invoice_filename])
                
                # Créer les boutons
                ttk.Button(button_frame, text="📄 HTML (Imprimer)", command=on_html, bootstyle="info").pack(pady=5, fill=X)
                ttk.Button(button_frame, text="📋 Word (Document)", command=on_word, bootstyle="primary").pack(pady=5, fill=X)
                ttk.Button(button_frame, text="👁️ Visualiser HTML", command=on_cancel, bootstyle="secondary").pack(pady=5, fill=X)
                
            except Exception as e:
                Messagebox.show_error(f"Erreur lors de l'impression de la facture: {str(e)}", "Erreur", parent=editor_window)
        
        def on_cancel():
            editor_window.destroy()
        
        # Bouton Imprimer unique (comme pour les rapports)
        ttk.Button(button_frame, text="Imprimer", command=on_print, bootstyle="success").pack(side=RIGHT, padx=(5, 0))
        ttk.Button(button_frame, text="Annuler", command=on_cancel, bootstyle="secondary").pack(side=RIGHT)
        
        # S'assurer que la fenêtre est visible et au premier plan
        editor_window.update_idletasks()
        editor_window.lift()
        editor_window.focus_force()
        
        return editor_window

    def generate_modified_invoice_content(self, invoice_number, date, client_name, client_phone, client_address, payment_method, products_tree, total_amount, company_name="GLOBAL-IT", invoice_title="FACTURE", company_address=None, company_contact=None, tva_rate="0", labor_cost="0", logo_path="logo/LOGO Global -it.png"):
        """Génère le contenu HTML de la facture modifiée au format professionnel."""
        # Valeurs par défaut pour les informations d'entreprise
        if company_address is None:
            company_address = "VENTE D'EQUIPEMENTS & SOLUTIONS INFORMATIQUES<br>Bangui, RCA<br>Benzvi, Rue de l'église christianisme"
        if company_contact is None:
            company_contact = "Tél: +236 72 52 38 40 | Email: info@global-it.ca<br>"
        # Récupérer les produits du treeview
        products = []
        for item in products_tree.get_children():
            values = products_tree.item(item)['values']
            if len(values) >= 4:
                products.append({
                    'name': values[0],
                    'quantity': float(values[1]),
                    'unit_price': float(values[2]),
                    'total': float(values[3])
                })
        
        # Générer le HTML au format professionnel (exactement comme le modèle PDF)
        html_content = f'''
<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Facture {invoice_number}</title>
    <style>
        @media print {{
            @page {{
                size: A4;
                margin: 1cm;
            }}
            body {{
                print-color-adjust: exact;
                -webkit-print-color-adjust: exact;
            }}
            .no-print {{
                display: none !important;
            }}
            .print-button {{
                display: none !important;
            }}
        }}
        
        * {{
            margin: 0;
            padding: 0;
            box-sizing: border-box;
        }}
        
        body {{
            font-family: 'Arial', sans-serif;
            font-size: 12px;
            line-height: 1.3;
            color: #000;
            background: white;
            width: 210mm;
            min-height: 297mm;
            margin: 0 auto;
            padding: 15mm;
        }}
        
        .invoice-header {{
            display: flex;
            justify-content: space-between;
            align-items: flex-start;
            margin-bottom: 30px;
            padding-bottom: 20px;
            border-bottom: 3px solid #000;
        }}
        
        .company-section {{
            width: 60%;
        }}
        
        .company-logo-container {{
            text-align: left;
            margin-bottom: 15px;
        }}
        
        .company-logo {{
            max-width: 150px;
            max-height: 80px;
            width: auto;
            height: auto;
            display: inline-block;
        }}
        
        .company-name {{
            font-size: 24px;
            font-weight: bold;
            color: #000;
            margin-bottom: 8px;
            text-transform: uppercase;
        }}
        
        .company-address {{
            font-size: 11px;
            color: #333;
            line-height: 1.4;
            margin-bottom: 8px;
        }}
        
        .company-contact {{
            font-size: 11px;
            color: #333;
            font-weight: bold;
        }}
        
        .invoice-details {{
            width: 35%;
            text-align: right;
            background: #f8f8f8;
            padding: 20px;
            border: 2px solid #000;
            border-radius: 0;
        }}
        
        .invoice-title {{
            font-size: 28px;
            font-weight: bold;
            color: #000;
            margin-bottom: 15px;
            text-transform: uppercase;
            letter-spacing: 2px;
        }}
        
        .invoice-number {{
            font-size: 14px;
            font-weight: bold;
            color: #000;
            margin-bottom: 8px;
            padding: 5px 0;
            border-bottom: 1px solid #ccc;
        }}
        
        .invoice-date {{
            font-size: 12px;
            color: #333;
            font-weight: normal;
        }}
        
        .client-section {{
            margin-bottom: 25px;
            background: #fafafa;
            padding: 20px;
            border-left: 4px solid #000;
        }}
        
        .client-title {{
            font-size: 16px;
            font-weight: bold;
            color: #000;
            margin-bottom: 12px;
            text-transform: uppercase;
            border-bottom: 2px solid #000;
            padding-bottom: 5px;
            display: inline-block;
        }}
        
        .client-info {{
            font-size: 12px;
            line-height: 1.5;
        }}
        
        .client-info p {{
            margin-bottom: 6px;
        }}
        
        .client-info strong {{
            color: #000;
            min-width: 80px;
            display: inline-block;
        }}
        
        .products-section {{
            margin-bottom: 20px;
        }}
        
        .products-table {{
            width: 100%;
            border-collapse: collapse;
            margin-bottom: 0;
            border: 2px solid #000;
            background: white;
        }}
        
        .products-table thead {{
            background: #000;
            color: white;
        }}
        
        .products-table th {{
            padding: 12px 8px;
            text-align: center;
            font-weight: bold;
            font-size: 11px;
            border: 1px solid #333;
            text-transform: uppercase;
        }}
        
        .products-table th:first-child {{
            text-align: left;
            padding-left: 15px;
        }}
        
        .products-table th:last-child {{
            text-align: right;
            padding-right: 15px;
        }}
        
        .products-table td {{
            padding: 10px 8px;
            border: 1px solid #000;
            font-size: 11px;
            vertical-align: middle;
        }}
        
        .products-table td:first-child {{
            text-align: left;
            padding-left: 15px;
            font-weight: normal;
        }}
        
        .products-table td:nth-child(2),
        .products-table td:nth-child(3) {{
            text-align: center;
        }}
        
        .products-table td:last-child {{
            text-align: right;
            padding-right: 15px;
            font-weight: bold;
        }}
        
        .products-table tbody tr:nth-child(even) {{
            background-color: #f9f9f9;
        }}
        
        .products-table tbody tr:hover {{
            background-color: #f0f0f0;
        }}
        
        .total-section {{
            margin-top: 20px;
            text-align: right;
        }}
        
        .total-table {{
            width: 40%;
            margin-left: auto;
            border-collapse: collapse;
            border: 2px solid #000;
        }}
        
        .total-table td {{
            padding: 10px 15px;
            border: 1px solid #000;
            font-size: 12px;
        }}
        
        .total-table td:first-child {{
            font-weight: bold;
            background: #f0f0f0;
            text-align: left;
        }}
        
        .total-table td:last-child {{
            font-weight: bold;
            text-align: right;
            font-size: 14px;
        }}
        
        .total-row {{
            background-color: #000 !important;
            color: white !important;
        }}
        
        .total-row td {{
            background-color: #000 !important;
            color: white !important;
            font-size: 16px !important;
            font-weight: bold !important;
        }}
        
        .payment-info {{
            margin-top: 25px;
            padding: 15px;
            background: #f5f5f5;
            border: 1px solid #ccc;
            font-size: 11px;
            font-weight: bold;
        }}
        
        .footer {{
            margin-top: 40px;
            padding-top: 20px;
            border-top: 2px solid #000;
            text-align: center;
            font-size: 10px;
            color: #666;
        }}
        
        .footer p {{
            margin-bottom: 5px;
        }}
        
        .footer .thank-you {{
            font-size: 12px;
            font-weight: bold;
            color: #000;
            margin-bottom: 10px;
            text-transform: uppercase;
        }}
        
        .print-button {{
            background: #000;
            color: white;
            border: none;
            padding: 12px 25px;
            font-size: 14px;
            font-weight: bold;
            cursor: pointer;
            margin-bottom: 20px;
            text-transform: uppercase;
            letter-spacing: 1px;
            transition: background 0.3s;
        }}
        
        .print-button:hover {{
            background: #333;
        }}
        
        .print-error {{
            animation: slideIn 0.3s ease-out;
        }}
        
        @keyframes slideIn {{
            from {{ transform: translateX(100%); opacity: 0; }}
            to {{ transform: translateX(0); opacity: 1; }}
        }}
        
        .company-legal {{
            font-size: 9px;
            color: #888;
            margin-top: 15px;
            text-align: center;
            line-height: 1.3;
        }}
    </style>
</head>
<body>
    <button class="print-button no-print" onclick="window.print()">🖨️ IMPRIMER LA FACTURE</button>
    
    <div class="invoice-header">
        <div class="company-section">
            <div class="company-logo-container">
                <img src="{logo_path}" alt="LOGO GLOBAL-IT" class="company-logo">
            </div>
            <div class="company-name">{company_name}</div>
            <div class="company-address">
                <strong>{company_address}</strong>
            </div>
            <div class="company-contact">
                {company_contact}
            </div>
        </div>
        <div class="invoice-details">
            <div class="invoice-title">{invoice_title}</div>
            <div class="invoice-number">N° {invoice_number}</div>
            <div class="invoice-date">Date: {date}</div>
        </div>
    </div>
    
    <div class="client-section">
        <div class="client-title">CLIENT</div>
        <div class="client-info">
            <p><strong>Raison sociale:</strong> {client_name}</p>
            {f'<p><strong>Téléphone:</strong> {client_phone}</p>' if client_phone else ''}
            {f'<p><strong>Adresse:</strong> {client_address}</p>' if client_address else ''}
            <p><strong>Mode de paiement:</strong> {payment_method}</p>
        </div>
    </div>
    
    <div class="products-section">
        <table class="products-table">
            <thead>
                <tr>
                    <th style="width: 45%;">DÉSIGNATION</th>
                    <th style="width: 12%;">QUANTITÉ</th>
                    <th style="width: 18%;">PRIX UNITAIRE<br><small>(FCFA)</small></th>
                    <th style="width: 25%;">MONTANT<br><small>(FCFA)</small></th>
                </tr>
            </thead>
            <tbody>'''
        
        for product in products:
            html_content += f'''
                <tr>
                    <td>{product['name']}</td>
                    <td>{product['quantity']:.1f}</td>
                    <td>{product['unit_price']:.2f}</td>
                    <td>{product['total']:.2f}</td>
                </tr>'''
        
        # Calculer le sous-total (produits uniquement)
        subtotal = 0.0
        for product in products:
            subtotal += product['total']
        
        # Calculer TVA et main d'oeuvre
        try:
            tva_rate_float = float(tva_rate)
            labor_float = float(labor_cost)
        except ValueError:
            tva_rate_float = 0.0
            labor_float = 0.0
        
        tva_amount = subtotal * (tva_rate_float / 100)
        total_with_labor = subtotal + labor_float
        total_with_tva = total_with_labor + tva_amount
        
        html_content += f'''
            </tbody>
        </table>
        
        <div class="total-section">
            <table class="total-table">
                <tr>
                    <td>SOUS-TOTAL</td>
                    <td>{subtotal:.2f} FCFA</td>
                </tr>'''
        
        # Ajouter main d'oeuvre si > 0
        if labor_float > 0:
            html_content += f'''
                <tr>
                    <td>MAIN D'OEUVRE</td>
                    <td>{labor_float:.2f} FCFA</td>
                </tr>'''
        
        # Ajouter TVA si > 0
        if tva_rate_float > 0:
            html_content += f'''
                <tr>
                    <td>TVA ({tva_rate_float}%)</td>
                    <td>{tva_amount:.2f} FCFA</td>
                </tr>'''
        
        html_content += f'''
                <tr class="total-row">
                    <td>TOTAL TTC</td>
                    <td>{total_with_tva:.2f} FCFA</td>
                </tr>
            </table>
        </div>
    </div>
    
    <div class="payment-info">
        <strong>Mode de paiement:</strong> {payment_method} | 
        <strong>Échéance:</strong> À réception de la facture | 
        <strong>Devise:</strong> FCFA
    </div>
    
    <div class="footer">
        <div class="thank-you">MERCI POUR VOTRE CONFIANCE</div>
        <p>
        
        <br><br><br>
        
        
        
        
        GLOBAL-IT - Votre partenaire technologique de confiance
        GLOBAL-IT SARL - Benzvi rue de l'église chritianisme - Email: info@global-it.ca
        </p>
        
        
    </div>
    
    <script>
        // Simple fonction d'impression comme dans maintest.py
        console.log("✅ Interface d'impression simplifiée chargée");
    </script>
</body>
</html>'''
        
        return html_content

    def generate_word_invoice(self, invoice_number, date, client_name, client_phone, client_address, payment_method, products_tree, total_amount, company_name="GLOBAL-IT", invoice_title="FACTURE", company_address=None, company_contact=None, tva_rate="0", labor_cost="0"):
        """Génère un document Word de la facture avec le même format que le PDF."""
        if not DOCX_AVAILABLE:
            Messagebox.show_error("La bibliothèque python-docx n'est pas installée.\nInstallez-la avec: pip install python-docx", "Erreur")
            return None
            
        try:
            # Valeurs par défaut pour les informations d'entreprise
            if company_address is None:
                company_address = "VENTE D'EQUIPEMENTS & SOLUTIONS INFORMATIQUES\nBangui, Benzvi Rue de l'Église Christianisme"
            if company_contact is None:
                company_contact = "Tél: +236 72523840 | Email: info@global-it.ca\n"
            
            # Créer un nouveau document
            doc = Document()
            
            # Configuration de la page (A4 standard)
            section = doc.sections[0]
            section.page_height = Inches(11.69)  # A4
            section.page_width = Inches(8.27)
            section.top_margin = Inches(0.59)    # 1.5cm
            section.bottom_margin = Inches(0.59) # 1.5cm
            section.left_margin = Inches(0.59)   # 1.5cm
            section.right_margin = Inches(0.59)  # 1.5cm
            
            # Style pour le document
            styles = doc.styles
            
            # Style pour l'en-tête de la société
            company_style = styles.add_style('CompanyStyle', WD_STYLE_TYPE.PARAGRAPH)
            company_style.font.name = 'Arial'
            company_style.font.size = Pt(24)
            company_style.font.bold = True
            company_style.font.color.rgb = RGBColor(0, 0, 0)
            
            # En-tête principal (comme le HTML)
            header_table = doc.add_table(rows=1, cols=2)
            header_table.autofit = False
            header_table.columns[0].width = Inches(4.5)   # 60% de la largeur
            header_table.columns[1].width = Inches(2.8)   # 35% de la largeur
            header_table.rows[0].height = Inches(1.2)
            
            # === COLONNE GAUCHE : Logo et infos société ===
            left_cell = header_table.cell(0, 0)
            
            # Logo (avec meilleure gestion d'erreur)
            try:
                logo_paths = [
                    "logo/LOGO Global -it.png",
                    "logo/Capture d'écran (8).png",
                    "logo/Capture d'écran (1).png",
                    "logo/Capture d'écran (15).png",
                    "logo/logo.png",
                    "logo/company_logo.png"
                ]
                
                logo_path = None
                for path in logo_paths:
                    if os.path.exists(path):
                        logo_path = path
                        break
                
                if logo_path:
                    # Ajouter le logo dans un paragraphe séparé
                    logo_paragraph = left_cell.paragraphs[0]
                    logo_run = logo_paragraph.add_run()
                    logo_run.add_picture(logo_path, width=Inches(1.8), height=Inches(0.8))
                    logo_paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    
            except Exception as logo_error:
                print(f"⚠️ Erreur logo: {logo_error}")
                # Continuer sans logo
                pass
            
            # Nom de la société
            company_paragraph = left_cell.add_paragraph()
            company_run = company_paragraph.add_run(company_name)
            company_run.font.name = 'Arial'
            company_run.font.size = Pt(24)
            company_run.font.bold = True
            company_run.font.color.rgb = RGBColor(0, 0, 0)
            company_paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            
            # Adresse société
            address_paragraph = left_cell.add_paragraph()
            address_text = address_paragraph.add_run(company_address)
            address_text.font.name = 'Arial'
            address_text.font.size = Pt(11)
            address_text.font.color.rgb = RGBColor(51, 51, 51)  # #333
            address_paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            
            # Contact
            contact_paragraph = left_cell.add_paragraph()
            contact_text = contact_paragraph.add_run(company_contact)
            contact_text.font.name = 'Arial'
            contact_text.font.size = Pt(11)
            contact_text.font.bold = True
            contact_text.font.color.rgb = RGBColor(51, 51, 51)
            contact_paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            
            # === COLONNE DROITE : Détails facture ===
            right_cell = header_table.cell(0, 1)
            right_cell.width = Inches(2.8)
            
            # Fond gris pour la cellule (simuler le style HTML)
            shading = OxmlElement('w:shd')
            shading.set(qn('w:fill'), 'F8F8F8')  # #f8f8f8
            right_cell._tc.get_or_add_tcPr().append(shading)
            
            # Bordure noire
            border = OxmlElement('w:tcBorders')
            for border_name in ['top', 'left', 'bottom', 'right']:
                b = OxmlElement(f'w:{border_name}')
                b.set(qn('w:val'), 'single')
                b.set(qn('w:sz'), '8')
                b.set(qn('w:color'), '000000')
                border.append(b)
            right_cell._tc.get_or_add_tcPr().append(border)
            
            # Padding
            cell_pr = right_cell._tc.get_or_add_tcPr()
            cell_mar = OxmlElement('w:tcMar')
            for mar in ['top', 'left', 'bottom', 'right']:
                m = OxmlElement(f'w:{mar}')
                m.set(qn('w:w'), '360')  # 0.25 inch
                m.set(qn('w:type'), 'dxa')
                cell_mar.append(m)
            cell_pr.append(cell_mar)
            
            # Titre FACTURE
            title_paragraph = right_cell.add_paragraph()
            title_run = title_paragraph.add_run(invoice_title)
            title_run.font.name = 'Arial'
            title_run.font.size = Pt(28)
            title_run.font.bold = True
            title_run.font.color.rgb = RGBColor(0, 0, 0)
            title_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Numéro facture
            num_paragraph = right_cell.add_paragraph()
            num_run = num_paragraph.add_run(f"N° {invoice_number}")
            num_run.font.name = 'Arial'
            num_run.font.size = Pt(14)
            num_run.font.bold = True
            num_run.font.color.rgb = RGBColor(0, 0, 0)
            num_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Date
            date_paragraph = right_cell.add_paragraph()
            date_run = date_paragraph.add_run(f"Date: {date}")
            date_run.font.name = 'Arial'
            date_run.font.size = Pt(14)
            date_run.font.color.rgb = RGBColor(0, 0, 0)
            date_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Ligne de séparation (comme le HTML)
            separator = doc.add_paragraph()
            separator_run = separator.add_run("_" * 80)
            separator_run.font.name = 'Arial'
            separator_run.font.size = Pt(12)
            separator.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Section client (comme le HTML)
            client_section = doc.add_paragraph()
            client_title = client_section.add_run("Informations du client")
            client_title.font.name = 'Arial'
            client_title.font.size = Pt(16)
            client_title.font.bold = True
            client_title.font.color.rgb = RGBColor(0, 0, 0)
            
            # Infos client
            client_info = f"""
Nom: {client_name}
Téléphone: {client_phone or 'Non spécifié'}
Adresse: {client_address or 'Non spécifiée'}
""".strip()
            
            client_info_para = doc.add_paragraph()
            client_info_run = client_info_para.add_run(client_info)
            client_info_run.font.name = 'Arial'
            client_info_run.font.size = Pt(12)
            client_info_run.font.color.rgb = RGBColor(0, 0, 0)
            
            # Section produits (comme le HTML)
            products_section = doc.add_paragraph()
            products_title = products_section.add_run("Détails des produits")
            products_title.font.name = 'Arial'
            products_title.font.size = Pt(16)
            products_title.font.bold = True
            products_title.font.color.rgb = RGBColor(0, 0, 0)
            
            # Tableau des produits (même structure que HTML)
            products_table = doc.add_table(rows=1, cols=4)
            products_table.autofit = False
            products_table.columns[0].width = Inches(3.5)  # Produit
            products_table.columns[1].width = Inches(1)    # Quantité
            products_table.columns[2].width = Inches(1.5)  # Prix U.
            products_table.columns[3].width = Inches(1.5)   # Total
            
            # En-têtes du tableau (comme HTML)
            hdr_cells = products_table.rows[0].cells
            headers = ["Produit", "Qté", "Prix U. (FCFA)", "Total (FCFA)"]
            for i, header in enumerate(headers):
                hdr_cells[i].text = header
                # Style en-tête
                for paragraph in hdr_cells[i].paragraphs:
                    for run in paragraph.runs:
                        run.font.name = 'Arial'
                        run.font.size = Pt(12)
                        run.font.bold = True
                        run.font.color.rgb = RGBColor(0, 0, 0)
            
            # Ajouter les produits
            for item in products_tree.get_children():
                item_data = products_tree.item(item)
                values = item_data.get('values', [])
                
                if values and len(values) >= 4:
                    row_cells = products_table.add_row().cells
                    row_cells[0].text = str(values[0])  # Produit
                    row_cells[1].text = str(values[1])  # Quantité
                    row_cells[2].text = str(values[2])  # Prix U.
                    row_cells[3].text = str(values[3])  # Total
                    
                    # Style pour les cellules de données
                    for cell in row_cells:
                        for paragraph in cell.paragraphs:
                            for run in paragraph.runs:
                                run.font.name = 'Arial'
                                run.font.size = Pt(11)
                                run.font.color.rgb = RGBColor(0, 0, 0)
            
            # Calculer le sous-total (produits uniquement)
            subtotal = 0.0
            for item in products_tree.get_children():
                item_data = products_tree.item(item)
                values = item_data.get('values', [])
                if values and len(values) >= 4:
                    subtotal += float(values[3])
            
            # Calculer TVA et main d'oeuvre pour les produits uniquement
            try:
                tva_rate_float = float(tva_rate)
                labor_float = float(labor_cost)
            except ValueError:
                tva_rate_float = 0.0
                labor_float = 0.0
            
            tva_amount = subtotal * (tva_rate_float / 100)
            total_with_labor = subtotal + labor_float
            total_with_tva = total_with_labor + tva_amount
            
            # Tableau des totaux (comme HTML) des produits uniquement 
            doc.add_paragraph()
            totals_table = doc.add_table(rows=1, cols=2)
            totals_table.autofit = False
            totals_table.columns[0].width = Inches(2.5)  # Libellé
            totals_table.columns[1].width = Inches(1.5)   # Montant
            totals_table.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            
            # Style pour le tableau des totaux
            for row in totals_table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        for run in paragraph.runs:
                            run.font.name = 'Arial'
                            run.font.size = Pt(12)
                            run.font.color.rgb = RGBColor(0, 0, 0)
            
            # SOUS-TOTAL du tableau totaux 
            row_cells = totals_table.add_row().cells
            row_cells[0].text = "SOUS-TOTAL"
            row_cells[1].text = f"{subtotal:.2f} FCFA"
            
            # MAIN D'OEUVRE si > 0
            if labor_float > 0:
                row_cells = totals_table.add_row().cells
                row_cells[0].text = "MAIN D'OEUVRE"
                row_cells[1].text = f"{labor_float:.2f} FCFA"
            
            # TVA si > 0 
            if tva_rate_float > 0:
                row_cells = totals_table.add_row().cells
                row_cells[0].text = f"TVA ({tva_rate_float}%)"
                row_cells[1].text = f"{tva_amount:.2f} FCFA"
            
            # TOTAL TTC (ligne finale) du tableau des totaux
            row_cells = totals_table.add_row().cells
            row_cells[0].text = "TOTAL TTC"
            row_cells[1].text = f"{total_with_tva:.2f} FCFA"
            
            # Style pour la ligne finale du tableau des totaux 
            for cell in row_cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.font.bold = True
                        run.font.size = Pt(14)
            
            # Pied de page (comme HTML) pour les factures uniquement 
            doc.add_paragraph()
            footer_separator = doc.add_paragraph()
            footer_run = footer_separator.add_run("_" * 80)
            footer_run.font.name = 'Arial'
            footer_run.font.size = Pt(12)
            footer_separator.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            footer_text = """MERCI POUR VOTRE CONFIANCE

GLOBAL-IT - Votre partenaire technologique de confiance

GLOBAL-IT SARL - Benzvi rue de l'églize chritianisme - Email: info@global-it.ca"""
            
            footer = doc.add_paragraph()
            footer_run = footer.add_run(footer_text)
            footer_run.font.name = 'Arial'
            footer_run.font.size = Pt(10)
            footer_run.font.color.rgb = RGBColor(102, 102, 102)  # #666
            footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Sauvegarder le document en interne dans le dossier "factures" 
            word_filename = f"facture_{invoice_number}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
            doc.save(word_filename)
            
            return word_filename
            
        except Exception as e:
            import traceback
            error_details = traceback.format_exc()
            print(f"❌ ERREUR Word: {e}")
            print(f"Détails: {error_details}")
            Messagebox.show_error(f"Erreur lors de la création du document Word:\n\n{str(e)}\n\nDétails:\n{error_details[-500:]}", "Erreur")
            return None

    

    def open_invoices_history(self):
        """Ouvre la fenêtre d'historique des factures."""
        history_window = ttk.Toplevel(self)
        history_window.title("Historique des Factures")
        
        # Centrer et dimensionner la fenêtre
        win_width = 1800
        win_height = 1000
        screen_width = history_window.winfo_screenwidth()
        screen_height = history_window.winfo_screenheight()
        x = int((screen_width / 2) - (win_width / 2))
        y = int((screen_height / 2) - (win_height / 2))
        history_window.geometry(f'{win_width}x{win_height}+{x}+{y}')
        
        history_window.transient(self)
        history_window.grab_set()
        
        # Frame principal
        main_frame = ttk.Frame(history_window, padding=20)
        main_frame.pack(fill=BOTH, expand=True)
        
        # Titre
        ttk.Label(main_frame, text="Historique des Factures", font=('-size 18 -weight bold')).pack(pady=(0, 20))
        
        # Treeview pour afficher les factures
        columns = ("invoice_number", "client_name", "total_amount", "date", "payment_method", "status")
        self.invoices_tree = ttk.Treeview(main_frame, columns=columns, show="headings", selectmode="browse", style="Compact.Treeview")
        
        # Configurer les colonnes
        self.invoices_tree.heading("invoice_number", text="N° Facture", anchor=W)
        self.invoices_tree.heading("client_name", text="Client", anchor=W)
        self.invoices_tree.heading("total_amount", text="Montant Total", anchor=E)
        self.invoices_tree.heading("date", text="Date", anchor=W)
        self.invoices_tree.heading("payment_method", text="Paiement", anchor=W)
        self.invoices_tree.heading("status", text="Statut", anchor=W)
        
        self.invoices_tree.column("invoice_number", width=150)
        self.invoices_tree.column("client_name", width=250)
        self.invoices_tree.column("total_amount", width=120, anchor=E)
        self.invoices_tree.column("date", width=180)
        self.invoices_tree.column("payment_method", width=120)
        self.invoices_tree.column("status", width=120)
        
        # Scrollbar
        scrollbar = ttk.Scrollbar(main_frame, orient="vertical", command=self.invoices_tree.yview)
        self.invoices_tree.configure(yscrollcommand=scrollbar.set)
        
        # Pack les widgets
        self.invoices_tree.pack(side=LEFT, fill=BOTH, expand=True)
        scrollbar.pack(side=RIGHT, fill=Y)
        
        # Boutons d'action
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill=X, pady=(20, 0))
        
        ttk.Button(button_frame, text="📄 Voir Détails", command=self.view_invoice_details, bootstyle="info").pack(side=LEFT, padx=5)
        ttk.Button(button_frame, text="🔄 Rafraîchir", command=self.refresh_invoices_list, bootstyle="secondary").pack(side=LEFT, padx=5)
        ttk.Button(button_frame, text="Fermer", command=history_window.destroy, bootstyle="secondary").pack(side=RIGHT, padx=5)
        
        # Charger les factures
        self.refresh_invoices_list()

    def refresh_invoices_list(self):
        """Rafraîchit la liste des factures."""
        # Vider le treeview
        for item in self.invoices_tree.get_children():
            self.invoices_tree.delete(item)
        
        # Récupérer les factures
        invoices = database.get_all_invoices()
        
        from datetime import datetime
        
        # Remplir le treeview
        for invoice in invoices:
            invoice_id, invoice_number, client_name, client_phone, client_address, total_amount, invoice_date, payment_method, status = invoice
            # Ajouter 1 heure pour le fuseau horaire de Bangui
            formatted_date = (datetime.fromisoformat(invoice_date) + timedelta(hours=1)).strftime('%d/%m/%Y %H:%M')
            formatted_amount = f"{total_amount:.2f} FCFA"
            
            self.invoices_tree.insert("", "end", values=(
                invoice_number, client_name, formatted_amount, formatted_date, payment_method, status
            ))

    def view_invoice_details(self):
        """Affiche les détails de la facture sélectionnée avec la nouvelle interface."""
        selected_item = self.invoices_tree.selection()
        if not selected_item:
            Messagebox.show_warning("Veuillez sélectionner une facture.", "Avertissement", parent=self)
            return
        
        # Récupérer les données de la ligne sélectionnée
        values = self.invoices_tree.item(selected_item[0])['values']
        invoice_number = values[0]
        
        # Trouver l'ID de la facture
        invoices = database.get_all_invoices()
        selected_invoice = None
        for invoice in invoices:
            if invoice[1] == invoice_number:
                selected_invoice = invoice
                break
        
        if not selected_invoice:
            Messagebox.show_error("Facture non trouvée.", "Erreur", parent=self)
            return
        
        # Utiliser la nouvelle interface d'édition
        self.print_invoice(selected_invoice[0])

    def print_selected_invoice(self):
        """Affiche la facture sélectionnée en HTML dans le navigateur pour impression."""
        selected_item = self.invoices_tree.selection()
        if not selected_item:
            Messagebox.show_warning("Veuillez sélectionner une facture.", "Avertissement", parent=self)
            return
        
        # Récupérer les données de la ligne sélectionnée
        values = self.invoices_tree.item(selected_item[0])['values']
        invoice_number = values[0]
        
        # Trouver l'ID de la facture
        invoices = database.get_all_invoices()
        selected_invoice = None
        for invoice in invoices:
            if invoice[1] == invoice_number:
                selected_invoice = invoice
                break
        
        if not selected_invoice:
            Messagebox.show_error("Facture non trouvée.", "Erreur", parent=self)
            return
        
        # 🎯 AFFICHAGE HTML POUR IMPRESSION
        try:
            print(f"🚀 AFFICHAGE HTML DE LA FACTURE: {invoice_number}")
            
            # Récupérer les données complètes de la facture
            invoice_id = selected_invoice[0]
            invoice_data = database.get_invoice_by_id(invoice_id)
            invoice_items = database.get_invoice_items(invoice_id)
            
            if not invoice_data:
                Messagebox.show_error("Données de facture non trouvées.", "Erreur", parent=self)
                return
            
            # Créer un TreeView temporaire avec les produits
            import tkinter as tk
            from tkinter import ttk
            
            temp_window = tk.Toplevel()
            temp_window.withdraw()  # Cacher la fenêtre temporaire
            temp_tree = ttk.Treeview(temp_window, columns=('product', 'quantity', 'price', 'total'), show='headings')
            
            # Ajouter les produits au TreeView temporaire
            for item in invoice_items:
                temp_tree.insert('', 'end', values=(
                    item[2],  # produit
                    item[3],  # quantité  
                    item[4],  # prix
                    item[5]   # total
                ))
            
            # Générer le contenu HTML
            html_content = self.generate_modified_invoice_content(
                invoice_data[1],  # invoice_number
                invoice_data[6],  # date
                invoice_data[2],  # client_name
                invoice_data[3] or "Non spécifié",  # client_phone
                invoice_data[4] or "Non spécifiée",  # client_address
                invoice_data[7],  # payment_method
                temp_tree,  # products_tree
                invoice_data[5]  # total_amount
            )
            
            # Créer le fichier HTML
            from datetime import datetime
            invoice_filename = f"facture_{invoice_data[1]}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.html"
            
            # Sauvegarder le fichier
            with open(invoice_filename, 'w', encoding='utf-8') as f:
                f.write(html_content)
            
            print(f"✅ Fichier HTML créé: {invoice_filename}")
            
            # Ouvrir dans le navigateur - Utiliser le serveur web si disponible
            if PRINT_SERVER_AVAILABLE:
                try:
                    print("🚀 Utilisation du serveur web pour l'impression...")
                    success = print_with_server(html_content, invoice_filename)
                    if success:
                        print("✅ Impression via serveur web réussie !")
                    else:
                        # Fallback sur l'ouverture normale
                        import webbrowser
                        import os
                        full_path = os.path.abspath(invoice_filename)
                        webbrowser.open(f'file://{full_path}')
                        print("⚠️ Fallback sur ouverture normale")
                except Exception as server_error:
                    print(f"❌ Erreur serveur web : {server_error}")
                    # Fallback sur l'ouverture normale
                    import webbrowser
                    import os
                    full_path = os.path.abspath(invoice_filename)
                    webbrowser.open(f'file://{full_path}')
                    print("⚠️ Fallback sur ouverture normale")
            else:
                # Ouvrir normalement si le serveur n'est pas disponible
                import webbrowser
                import os
                full_path = os.path.abspath(invoice_filename)
                webbrowser.open(f'file://{full_path}')
                print("ℹ️ Serveur web non disponible - Ouverture normale")
            
            print(f"✅ Navigateur ouvert pour impression")
            
            # Fermer la fenêtre temporaire
            temp_window.destroy()
            
            Messagebox.show_info(f"Facture {invoice_number} ouverte dans le navigateur.\nCliquez sur 'Imprimer facture' pour choisir PDF ou imprimante.", "Impression", parent=self)
            
        except Exception as e:
            print(f"❌ Erreur lors de l'affichage HTML: {e}")
            import traceback
            error_details = traceback.format_exc()
            Messagebox.show_error(f"Erreur lors de l'affichage:\n\n{str(e)}\n\nDétails:\n{error_details[-500:]}", "Erreur", parent=self)

    def clear_cart(self, cart_window, confirm=True):
        if confirm:
            response = Messagebox.show_question("Êtes-vous sûr de vouloir vider le panier ?", "Vider le panier", parent=cart_window)
            if not (response == "Yes" or response == True or str(response).lower() in ["yes", "oui", "true"]):
                return
        self.pending_sales.clear()
        self.pending_sales_button.config(text="Panier (0)")
        if cart_window.winfo_exists(): cart_window.destroy()

    def on_stock_in_product(self, product):
        p_id, p_name, *_ = product
        add_quantity_str = Querybox.get_string(f"Quelle quantité de '{p_name}' ajouter ?", "Entrée en stock")
        if add_quantity_str:
            try:
                add_quantity = int(add_quantity_str)
                if add_quantity > 0:
                    database.update_product_quantity(p_id, add_quantity)
                    database.record_stock_movement(p_id, 'entrée', add_quantity)
                    self.refresh_product_list()
            except (ValueError, TypeError):
                Messagebox.show_error("Veuillez entrer un nombre valide.", "Erreur")

    def on_sell_product(self, product):
        p_id, p_name, _, _, p_curr_q, p_alert, _, p_sell, *_ = product
        sell_quantity_str = Querybox.get_string(f"Quelle quantité de '{p_name}' vendre ?", "Vente")
        if sell_quantity_str:
            try:
                sell_quantity = int(sell_quantity_str)
                if 0 < sell_quantity <= p_curr_q:
                    total_price = sell_quantity * p_sell
                    database.update_product_quantity(p_id, -sell_quantity)
                    database.record_stock_movement(p_id, 'sortie', -sell_quantity)
                    database.record_sale(p_id, sell_quantity, total_price)
                    if p_curr_q - sell_quantity <= p_alert:
                        Messagebox.show_warning(f"Le stock de '{p_name}' ({p_curr_q - sell_quantity}) est bas.", "Stock faible", parent=self)
                    self.refresh_product_list()
                else:
                    Messagebox.show_error(f"Stock insuffisant. Il ne reste que {p_curr_q} unité(s) de '{p_name}'.", "Erreur", parent=self)
            except (ValueError, TypeError):
                Messagebox.show_error("Veuillez entrer un nombre valide.", "Erreur")

    def _create_product_form(self, title, save_command):
        form_window = ttk.Toplevel(self)
        form_window.title(title)
        form_window.geometry("650x1000")
        form_window.transient(self)
        form_window.grab_set()
        
        frame = ttk.Frame(form_window, padding=20)
        frame.pack(fill=BOTH, expand=True)


        # --- Section Informations Générales ---
        info_frame = ttk.Labelframe(frame, text="Informations Générales", padding=10)
        info_frame.pack(fill=X, pady=(0, 15))
        info_frame.grid_columnconfigure(1, weight=1)

        entries = {}
        info_fields = {
            "Nom": {"type": "text"},
            "Catégorie": {"type": "combo"},
            "Indicateur de quantité": {"type": "text"},
        }

        for i, (field, props) in enumerate(info_fields.items()):
            ttk.Label(info_frame, text=f"{field}:", font=('-size 11')).grid(row=i, column=0, sticky=W, pady=5, padx=(0, 10))
            if props.get("type") == "combo":
                categories = [""] + database.get_distinct_categories()
                entry = ttk.Combobox(info_frame, values=categories)
            else:
                entry = ttk.Entry(info_frame)
            entry.grid(row=i, column=1, sticky=EW, pady=5)
            entries[field] = entry

        # --- Section Prix et Stock ---
        pricing_frame = ttk.Labelframe(frame, text="Prix et Stock", padding=10)
        pricing_frame.pack(fill=X, pady=(0, 15))
        pricing_frame.grid_columnconfigure(1, weight=1)

        pricing_fields = {
            "Quantité actuelle": {"type": "numeric"},
            "Seuil d'alerte": {"type": "numeric"},
            "Prix d'achat": {"type": "numeric"},
            "Prix de vente unitaire": {"type": "numeric"},
            "Prix de vente global": {"type": "numeric", "state": "readonly"}
        }

        for i, (field, props) in enumerate(pricing_fields.items()):
            ttk.Label(pricing_frame, text=f"{field}:", font=('-size 11')).grid(row=i, column=0, sticky=W, pady=5, padx=(0, 10))
            entry = ttk.Entry(pricing_frame, state=props.get("state", "normal"))
            entry.grid(row=i, column=1, sticky=EW, pady=5)
            entries[field] = entry

        # Fonction pour mettre à jour le prix de vente global
        def _update_total_price(event=None):
            try:
                qty_str = entries["Quantité actuelle"].get().replace(',', '.')
                unit_price_str = entries["Prix de vente unitaire"].get().replace(',', '.')
                qty = float(qty_str or 0)
                unit_price = float(unit_price_str or 0)
                total = qty * unit_price
                entries["Prix de vente global"].config(state="normal")
                entries["Prix de vente global"].delete(0, "end")
                entries["Prix de vente global"].insert(0, f"{total:.2f}")
                entries["Prix de vente global"].config(state="readonly")
            except ValueError:
                entries["Prix de vente global"].config(state="normal")
                entries["Prix de vente global"].delete(0, "end")
                entries["Prix de vente global"].insert(0, "")
                entries["Prix de vente global"].config(state="readonly")

        entries["Quantité actuelle"].bind("<KeyRelease>", _update_total_price)
        entries["Prix de vente unitaire"].bind("<KeyRelease>", _update_total_price)

        # --- Section Image If product is not exist---
        image_frame = ttk.Labelframe(frame, text="Image du Produit", padding=10)
        image_frame.pack(fill=X, pady=(0, 15))
        image_frame.grid_columnconfigure(1, weight=1)

        form_window.image_preview = ttk.Label(image_frame, text="Aucune image", bootstyle="secondary", anchor=CENTER)
        form_window.image_preview.grid(row=0, column=0, rowspan=2, padx=(0, 10), pady=5, ipadx=10, ipady=30)

        def select_image():
            from tkinter import filedialog
            filepath = filedialog.askopenfilename(title="Choisir une image", filetypes=(("Fichiers image", "*.jpg *.jpeg *.png"), ("Tous les fichiers", "*.*")))
            if filepath:
                form_window.image_path = filepath
                form_window.image_path_label.config(text=os.path.basename(filepath))
                try:
                    img = Image.open(filepath).resize((150, 150), Image.Resampling.LANCZOS)
                    ctk_img = ImageTk.PhotoImage(img)
                    form_window.image_preview.config(image=ctk_img, text="")
                    form_window.image_preview.image = ctk_img
                except:
                    form_window.image_preview.config(image=None, text="Image\nInvalide")

        form_window.image_path = None
        form_window.image_path_label = ttk.Label(image_frame, text="Aucun fichier sélectionné.", anchor=W, wraplength=250)
        form_window.image_path_label.grid(row=0, column=1, padx=10, sticky="w")
        ttk.Button(image_frame, text="Parcourir...", command=select_image, bootstyle="primary-outline").grid(row=1, column=1, padx=10, sticky="w", pady=(5,0))
            
        # --- Boutons d'action ---
        button_frame = ttk.Frame(frame)
        button_frame.pack(fill=X, pady=(10, 0))
        button_frame.grid_columnconfigure((0, 1), weight=1)
        
        ttk.Button(button_frame, text="Sauvegarder", command=save_command, bootstyle="success").grid(row=0, column=0, padx=5, pady=5, sticky=EW)
        ttk.Button(button_frame, text="Annuler", command=form_window.destroy, bootstyle="secondary").grid(row=0, column=1, padx=5, pady=5, sticky=EW)
        
        return form_window, entries

    def open_add_product_window(self):
        add_window, entries = self._create_product_form("Ajouter un nouveau produit", lambda: self.save_product(entries, add_window))
        entries["Quantité actuelle"].insert(0, "0")

    def save_product(self, entries, add_window):
        try:
            name, category = entries["Nom"].get(), entries["Catégorie"].get()
            if not name or not category:
                Messagebox.show_error("Le nom et la catégorie sont obligatoires.", "Erreur", parent=add_window)
                return
            
            database.add_product(
                name=name, category=category,
                quantity_indicator=entries["Indicateur de quantité"].get(),
                initial_quantity=float(entries["Quantité actuelle"].get().replace(',', '.') or 0),
                alert_threshold=float(entries["Seuil d'alerte"].get().replace(',', '.') or 0),
                purchase_price=float(entries["Prix d'achat"].get().replace(',', '.') or 0),
                sell_price=float(entries["Prix de vente unitaire"].get().replace(',', '.') or 0),
                image_path=add_window.image_path
            )
            Messagebox.show_info(f"Le produit '{name}' a été ajouté avec succès.", "Succès", parent=add_window)
            add_window.destroy()
            self.refresh_product_list()
            self.display_categories()
            self.refresh_admin_product_list()
        except ValueError:
            Messagebox.show_error("Veuillez entrer des nombres valides.", "Erreur de validation", parent=add_window)
        except Exception as e:
            Messagebox.show_error(f"Une erreur inattendue est survenue : {e}", "Erreur", parent=add_window)

    def open_edit_product_window(self, product_id):
        product = database.get_product_by_id(product_id)
        if not product: return Messagebox.show_error("Produit non trouvé.", "Erreur", parent=self.admin_frame)
        
        p_id, p_name, p_q_ind, p_init_q, p_curr_q, p_alert, p_buy, p_sell, _, p_img, _, p_cat = product
        edit_window, entries = self._create_product_form("Modifier le produit", lambda: self.save_edited_product(p_id, entries, edit_window))
        
        entries["Nom"].insert(0, p_name)
        entries["Catégorie"].set(p_cat)
        entries["Indicateur de quantité"].insert(0, p_q_ind)
        entries["Quantité actuelle"].insert(0, str(p_curr_q))
        entries["Seuil d'alerte"].insert(0, str(p_alert))
        entries["Prix d'achat"].insert(0, str(p_buy))
        entries["Prix de vente unitaire"].insert(0, str(p_sell))
        entries["Quantité actuelle"].event_generate("<KeyRelease>")

        edit_window.image_path = p_img
        if p_img and os.path.exists(p_img):
            edit_window.image_path_label.config(text=os.path.basename(p_img))
            try:
                img = Image.open(p_img).resize((150, 150), Image.Resampling.LANCZOS)
                ctk_img = ImageTk.PhotoImage(img)
                edit_window.image_preview.config(image=ctk_img, text="")
                edit_window.image_preview.image = ctk_img
            except:
                edit_window.image_preview.config(image=None, text="Image\nInvalide")

    def save_edited_product(self, product_id, entries, window):
        try:
            data = {
                'name': entries["Nom"].get(), 'category': entries["Catégorie"].get(),
                'quantity_indicator': entries["Indicateur de quantité"].get(),
                'current_quantity': float(entries["Quantité actuelle"].get().replace(',', '.') or 0),
                'alert_threshold': float(entries["Seuil d'alerte"].get().replace(',', '.') or 0),
                'purchase_price': float(entries["Prix d'achat"].get().replace(',', '.') or 0),
                'sell_price': float(entries["Prix de vente unitaire"].get().replace(',', '.') or 0),
                'image_path': window.image_path
            }
            if not data['name'] or not data['category']:
                return Messagebox.show_error("Le nom et la catégorie sont obligatoires.", "Erreur", parent=window)
            
            database.update_product(product_id, data)
            Messagebox.show_info("Produit mis à jour avec succès.", "Succès", parent=window)
            window.destroy()
            self.refresh_admin_product_list()
            self.refresh_product_list()
            self.display_categories()
        except ValueError:
            Messagebox.show_error("Veuillez entrer des nombres valides.", "Erreur de validation", parent=window)
        except Exception as e:
            Messagebox.show_error(f"Une erreur inattendue est survenue : {e}", "Erreur", parent=window)

    def on_delete_product(self, product_id, product_name):
        response = Messagebox.show_question(f"Êtes-vous sûr de vouloir supprimer le produit '{product_name}' ?\nCette action est irréversible.", "Confirmer la suppression", parent=self.admin_frame)
        if response == "Yes" or response == True or str(response).lower() in ["yes", "oui", "true"]:
            database.delete_product(product_id)
            self.refresh_admin_product_list()
            self.refresh_product_list()
            Messagebox.show_info(f"Le produit '{product_name}' a été supprimé.", "Succès")

    def refresh_admin_product_list(self):
        for widget in self.admin_products_frame.winfo_children():
            widget.destroy()

        container = ttk.Frame(self.admin_products_frame)
        container.pack(fill=BOTH, expand=True)

        columns = ("id", "name", "category", "qty", "sell_price")
        self.product_tree = ttk.Treeview(
            master=container,
            columns=columns,
            show="headings",
            bootstyle="primary",
            style="Compact.Treeview",
            selectmode="browse"
        )

        self.product_tree.heading("id", text="ID", anchor=W)
        self.product_tree.heading("name", text="Nom", anchor=W)
        self.product_tree.heading("category", text="Catégorie", anchor=W)
        self.product_tree.heading("qty", text="Qté", anchor=E)
        self.product_tree.heading("sell_price", text="Prix Vente", anchor=E)

        self.product_tree.column("id", width=50, stretch=False)
        self.product_tree.column("name", width=250)
        self.product_tree.column("category", width=150)
        self.product_tree.column("qty", width=80, stretch=False, anchor=E)
        self.product_tree.column("sell_price", width=100, stretch=False, anchor=E)

        products = database.get_all_products()
        for product in products:
            p_id, p_name, _, _, p_curr_q, _, p_buy, p_sell, _, _, _, p_cat = product
            values = (p_id, p_name, p_cat, p_curr_q, f"{p_sell:.2f} FCFA")
            self.product_tree.insert("", END, values=values, iid=p_id)

        self.product_tree.pack(fill=BOTH, expand=True)

        # --- Action buttons for selected item ---
        action_bar = ttk.Frame(container)
        action_bar.pack(fill=X, pady=(5,0))

        def on_action_click(action):
            selected_id = self.product_tree.focus()
            if not selected_id:
                return Messagebox.show_warning("Veuillez sélectionner un produit dans la liste.", "Aucune sélection")
            if action == 'edit':
                self.open_edit_product_window(selected_id)
            elif action == 'delete':
                product_name = self.product_tree.item(selected_id, "values")[1]
                self.on_delete_product(selected_id, product_name)

        ttk.Button(action_bar, text="Modifier le produit sélectionné", bootstyle="warning", command=lambda: on_action_click('edit')).pack(side=LEFT, expand=True, fill=X, padx=(0,5))
        ttk.Button(action_bar, text="Supprimer le produit sélectionné", bootstyle="danger", command=lambda: on_action_click('delete')).pack(side=LEFT, expand=True, fill=X)

        def on_double_click(event):
            item_id = self.product_tree.identify_row(event.y)
            if item_id:
                self.open_edit_product_window(item_id)
        self.product_tree.bind("<Double-1>", on_double_click)

    def display_sales_report(self, start_date=None, end_date=None):
        for widget in self.sales_report_frame.winfo_children(): widget.destroy()

        if start_date is None or end_date is None:
            start_dt, end_dt = self._get_date_range_from_entries(self.sales_start_date_entry, self.sales_end_date_entry)
            if not start_dt or not end_dt: return
        else:
            start_dt, end_dt = start_date, end_date

        sales_data = database.get_sales_details_by_date(start_dt, end_dt)
        movements_data = database.get_stock_movements_by_date(start_dt, end_dt)

        combined_data = []
        # Ajouter les ventes (sorties)
        for sale in sales_data:
            name, qty, price, sale_date, remaining_qty, purchase_price, initial_quantity = sale
            unit_purchase_price = (purchase_price / initial_quantity) if initial_quantity > 0 else 0
            combined_data.append({
                "date": datetime.fromisoformat(sale_date),
                "type": "Sortie",
                "name": name,
                "qty": qty,
                "remaining_stock": remaining_qty,
                "purchase_price": unit_purchase_price, # Utiliser le prix d'achat unitaire
                "price": price
            })

        # Ajouter les entrées
        for movement in movements_data:
            name, mov_type, qty, date_str, remaining_qty = movement
            if mov_type == 'entrée':
                combined_data.append({
                    "date": datetime.fromisoformat(date_str),
                    "type": "Entrée",
                    "name": name,
                    "qty": qty,
                    "remaining_stock": remaining_qty
                })

        if not combined_data:
            ttk.Label(self.sales_report_frame, text="Aucune donnée pour la période sélectionnée.").pack(pady=10)
            return

        # Trier les données combinées par date
        combined_data.sort(key=lambda x: x['date'], reverse=True)

        # --- KPIs (basés uniquement sur les ventes) ---
        kpi_frame = ttk.Frame(self.sales_report_frame)
        kpi_frame.pack(fill=X, pady=(0, 15))
        kpi_frame.grid_columnconfigure((0, 1), weight=1)

        total_revenue = sum(item.get('price', 0) for item in combined_data if item['type'] == 'Sortie')
        total_profit = sum(item.get('price', 0) - (item['qty'] * item.get('purchase_price', 0)) for item in combined_data if item['type'] == 'Sortie')

        ttk.Label(kpi_frame, text=f"Chiffre d'affaires\n{total_revenue:.2f} FCFA", font=('-size 18'), bootstyle="success", anchor=CENTER, padding=10).grid(row=0, column=0, padx=(0, 5), sticky="ew")
        ttk.Label(kpi_frame, text=f"Bénéfice\n{total_profit:.2f} FCFA", font=('-size 18'), bootstyle="info", anchor=CENTER, padding=10).grid(row=0, column=1, padx=(5, 0), sticky="ew")

        # --- Tableau détaillé des mouvements ---
        table_frame = ttk.Labelframe(self.sales_report_frame, text="Détail des Ventes et Entrées", bootstyle="primary", padding=10)
        table_frame.pack(fill=BOTH, expand=True)

        columns = ("product", "type", "qty", "date", "remaining_stock")
        sales_tree = ttk.Treeview(
            table_frame,
            columns=columns,
            show="headings",
            bootstyle="primary",
            style="Compact.Treeview"
        )

        sales_tree.heading("product", text="Produit", anchor=W)
        sales_tree.heading("type", text="Type", anchor=W)
        sales_tree.heading("qty", text="Qté", anchor=E)
        sales_tree.heading("date", text="Date", anchor=W)
        sales_tree.heading("remaining_stock", text="Stock Restant", anchor=E)

        sales_tree.column("product", width=250)
        sales_tree.column("type", width=100, anchor=W)
        sales_tree.column("qty", width=80, anchor=E)
        sales_tree.column("date", width=160, anchor=W)
        sales_tree.column("remaining_stock", width=120, anchor=E)

        daily_sales = {}
        for item in combined_data:
            name = item['name']
            qty = item['qty']
            
            if item['type'] == 'Sortie':
                if name not in daily_sales:
                    daily_sales[name] = {'quantity': 0, 'remaining': 0}
                daily_sales[name]['quantity'] += qty
                daily_sales[name]['remaining'] = item['remaining_stock']

            formatted_date = (item['date'] + timedelta(hours=1)).strftime('%d/%m/%Y %H:%M:%S')

            qty_display = f"{qty:.0f}" if item["type"] == "Entrée" else f"{qty:.0f}"
            remaining_stock_display = f"{item['remaining_stock']:.0f}" if item['remaining_stock'] is not None else ""

            sales_tree.insert("", END, values=(name, item['type'], qty_display, formatted_date, remaining_stock_display))
        sales_tree.pack(fill=BOTH, expand=True)

        # --- Résumé par produit (uniquement pour les ventes) ---
        summary_frame = ttk.Labelframe(self.sales_report_frame, text="Résumé par Produit (Ventes)", bootstyle="secondary", padding=10)
        summary_frame.pack(fill=X, padx=5, pady=(20,5))

        summary_content = ScrolledFrame(summary_frame, autohide=True, height=100)
        summary_content.pack(fill=X, expand=True)

        if not daily_sales:
            ttk.Label(summary_content, text="Aucune vente à résumer.").pack(anchor=W)
        else:
            for name, data in daily_sales.items():
                ttk.Label(summary_content, text=f" • {name}: {data['quantity']} vendu(s), {data['remaining']} restant(s)", font=('-size 10')).pack(anchor=W)

            # Ajout des totaux dans le résumé
            ttk.Separator(summary_content, bootstyle="secondary").pack(fill=X, pady=10)
            
            totals_frame = ttk.Frame(summary_content)
            totals_frame.pack(fill=X, padx=5)
            
            ttk.Label(totals_frame, text="Chiffre d'affaires total:", font=('-size 11 -weight bold')).pack(side=LEFT)
            ttk.Label(totals_frame, text=f"{total_revenue:.2f} FCFA", font=('-size 11 -weight bold'), bootstyle="success").pack(side=RIGHT)
            
            profit_frame = ttk.Frame(summary_content)
            profit_frame.pack(fill=X, pady=(5,0), padx=5)

            ttk.Label(profit_frame, text="Bénéfice total:", font=('-size 11 -weight bold')).pack(side=LEFT)
            ttk.Label(profit_frame, text=f"{total_profit:.2f} FCFA", font=('-size 11 -weight bold'), bootstyle="info").pack(side=RIGHT)

    def display_today_sales_report(self):
        today = datetime.now().date()
        date_str = today.strftime('%d/%m/%Y')
        self.sales_start_date_entry.entry.delete(0, END)
        self.sales_start_date_entry.entry.insert(0, date_str)
        self.sales_end_date_entry.entry.delete(0, END)
        self.sales_end_date_entry.entry.insert(0, date_str)
        self.display_sales_report()

    def print_sales_report(self):
        start_dt, end_dt = self._get_date_range_from_entries(self.sales_start_date_entry, self.sales_end_date_entry)
        if not start_dt or not end_dt: return

        self.export_html_report(start_dt, end_dt)

    def on_reports_tab_selected(self, event):
        selected_tab_text = event.widget.tab(event.widget.select(), "text")
        if selected_tab_text == "Ventes de la semaine":
            self.display_sales_chart()

    def display_sales_chart(self):
        if FigureCanvasTkAgg is None: 
            return Messagebox.show_error("Veuillez installer 'matplotlib' pour utiliser cette fonctionnalité.", "Dépendance manquante")

        sales_data = database.get_weekly_sales_summary()
        
        # Créer un dictionnaire pour stocker les ventes par jour pour les 7 derniers jours
        today = datetime.now().date()
        last_7_days = [today - timedelta(days=i) for i in range(6, -1, -1)]
        sales_by_day = {day.strftime('%Y-%m-%d'): 0 for day in last_7_days}

        for day_str, total in sales_data:
            if day_str in sales_by_day:
                sales_by_day[day_str] = total

        days_labels = [day.strftime('%a') for day in last_7_days] # Ex: ['Lun', 'Mar', ...]
        daily_totals = list(sales_by_day.values())

        if self.chart_canvas: 
            self.chart_canvas.get_tk_widget().destroy() # Destroy previous canvas if it exists
        
        plt.style.use('dark_background' if self.style.theme.type == 'dark' else 'default')
        fig, ax = plt.subplots(figsize=(1, 2), constrained_layout=True, dpi=72)
        bars = ax.bar(days_labels, daily_totals, color=self.style.colors.primary)
        
        ax.set_title("Ventes de la semaine", fontsize=12)
        ax.set_ylabel("Total des Ventes (FCFA)", fontsize=8)
        ax.set_xlabel("Jour", fontsize=8)
        ax.tick_params(axis='x', rotation=0, labelsize=8)
        ax.tick_params(axis='y', labelsize=8)

        self.chart_canvas = FigureCanvasTkAgg(fig, master=self.chart_frame)
        self.chart_canvas.draw()
        self.chart_canvas.get_tk_widget().pack(fill=BOTH, expand=True)

    def export_html_report(self, start_dt, end_dt):
        """Génère un rapport de ventes en format HTML avec un design amélioré pour l'impression"""
        sales_data = database.get_sales_details_by_date(start_dt, end_dt)
        movements_data = database.get_stock_movements_by_date(start_dt, end_dt)

        combined_data = []
        for sale in sales_data:
            name, qty, price, sale_date, remaining_qty, purchase_price, initial_quantity = sale
            unit_purchase_price = (purchase_price / initial_quantity) if initial_quantity > 0 else 0
            combined_data.append({
                "date": datetime.fromisoformat(sale_date),
                "type": "Sortie",
                "name": name,
                "qty": qty,
                "remaining_stock": remaining_qty,
                "purchase_price": unit_purchase_price,
                "price": price
            })

        for movement in movements_data:
            name, mov_type, qty, date_str, remaining_qty = movement
            if mov_type == 'entrée':
                combined_data.append({
                    "date": datetime.fromisoformat(date_str),
                    "type": "Entrée",
                    "name": name,
                    "qty": qty,
                    "remaining_stock": remaining_qty
                })

        if not combined_data:
            return Messagebox.show_info("Aucune donnée à exporter pour la période sélectionnée.", "Rapport des ventes", parent=self.admin_frame)

        combined_data.sort(key=lambda x: x['date'], reverse=True)

        # Calcul des KPIs
        total_revenue = sum(item.get('price', 0) for item in combined_data if item['type'] == 'Sortie')
        total_profit = sum(item.get('price', 0) - (item['qty'] * item.get('purchase_price', 0)) for item in combined_data if item['type'] == 'Sortie')

        # Préparation du résumé par produit
        daily_sales = {}
        for item in combined_data:
            name = item['name']
            qty = item['qty']
            
            if item['type'] == 'Sortie':
                if name not in daily_sales:
                    daily_sales[name] = {'quantity': 0, 'remaining': 0}
                daily_sales[name]['quantity'] += qty
                daily_sales[name]['remaining'] = item['remaining_stock']

        # Génération du HTML
        report_filename = f"rapport_ventes_{datetime.now().strftime('%Y%m%d_%H%M%S')}.html"
        
        try:
            with open(report_filename, 'w', encoding='utf-8') as f:
                f.write(f'''
<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Rapport de Gestion de Stock</title>
    <style>
        @media print {{
            @page {{
                size: A4;
                margin: 1cm;
            }}
            body {{
                print-color-adjust: exact;
                -webkit-print-color-adjust: exact;
            }}
            .no-print {{
                display: none;
            }}
        }}
        
        body {{
            font-family: Arial, sans-serif;
            line-height: 1.6;
            color: #333;
            margin: 0;
            padding: 20px;
            background-color: #f9f9f9;
        }}
        
        .container {{
            max-width: 210mm;
            margin: 0 auto;
            background-color: white;
            padding: 20px;
            box-shadow: 0 0 10px rgba(0,0,0,0.1);
        }}
        
        .header {{
            text-align: center;
            padding: 20px 0;
            border-bottom: 2px solid #2c3e50;
            margin-bottom: 20px;
        }}
        
        .header h1 {{
            color: #2c3e50;
            margin: 0;
            font-size: 24px;
        }}
        
        .header p {{
            margin: 5px 0;
            color: #7f8c8d;
        }}
        
        .kpi-container {{
            display: flex;
            justify-content: space-between;
            margin-bottom: 30px;
        }}
        
        .kpi-box {{
            flex: 1;
            padding: 15px;
            text-align: center;
            border-radius: 5px;
            margin: 0 10px;
        }}
        
        .kpi-revenue {{
            background-color: #e8f5e9;
            border: 1px solid #81c784;
        }}
        
        .kpi-profit {{
            background-color: #e3f2fd;
            border: 1px solid #64b5f6;
        }}
        
        .kpi-box h2 {{
            margin: 0;
            font-size: 16px;
            color: #555;
        }}
        
        .kpi-box p {{
            font-size: 22px;
            font-weight: bold;
            margin: 10px 0 0 0;
        }}
        
        .section {{
            margin-bottom: 30px;
        }}
        
        .section-title {{
            background-color: #2c3e50;
            color: white;
            padding: 10px 15px;
            margin: 0 0 15px 0;
            border-radius: 5px;
            font-size: 16px;
        }}
        
        table {{
            width: 100%;
            border-collapse: collapse;
            margin-bottom: 20px;
        }}
        
        th, td {{
            padding: 10px;
            text-align: left;
            border-bottom: 1px solid #ddd;
        }}
        
        th {{
            background-color: #f2f2f2;
            font-weight: bold;
        }}
        
        tr:nth-child(even) {{
            background-color: #f9f9f9;
        }}
        
        .summary-item {{
            display: flex;
            justify-content: space-between;
            padding: 5px 0;
            border-bottom: 1px dashed #ddd;
        }}
        
        .summary-total {{
            font-weight: bold;
            margin-top: 15px;
            padding-top: 10px;
            border-top: 2px solid #ddd;
        }}
        
        .print-button {{
            background-color: #2c3e50;
            color: white;
            border: none;
            padding: 10px 20px;
            font-size: 16px;
            cursor: pointer;
            border-radius: 5px;
            margin-bottom: 20px;
        }}
        
        .print-button:hover {{
            background-color: #1a252f;
        }}
    </style>
</head>
<body>
    <div class="container">
        <button class="print-button no-print" onclick="window.print()">Imprimer le rapport</button>
        
        <div class="header">
            <h1>RAPPORT DE GESTION DE STOCK</h1>
            <p>Période du {start_dt.strftime('%d/%m/%Y')} au {end_dt.strftime('%d/%m/%Y')}</p>
            <p>Date d'impression: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}</p>
        </div>
        
        <div class="kpi-container">
            <div class="kpi-box kpi-revenue">
                <h2>Chiffre d'affaires total</h2>
                <p>{total_revenue:.2f} FCFA</p>
            </div>
            <div class="kpi-box kpi-profit">
                <h2>Bénéfice total</h2>
                <p>{total_profit:.2f} FCFA</p>
            </div>
        </div>
        
        <div class="section">
            <h3 class="section-title">DÉTAIL DES MOUVEMENTS</h3>
            <table>
                <thead>
                    <tr>
                        <th>Produit</th>
                        <th>Type</th>
                        <th>Qté</th>
                        <th>Date</th>
                        <th>Stock Restant</th>
                    </tr>
                </thead>
                <tbody>
''')

                for item in combined_data:
                    name = item['name']
                    qty = item['qty']
                    formatted_date = item['date'].strftime('%d/%m/%Y %H:%M:%S')
                    qty_display = f"{qty:.0f}"
                    remaining_stock_display = f"{item['remaining_stock']:.0f}" if item['remaining_stock'] is not None else ""
                    
                    row_class = "sortie" if item['type'] == "Sortie" else "entree"
                    f.write(f'''
                    <tr class="{row_class}">
                        <td>{name}</td>
                        <td>{item['type']}</td>
                        <td>{qty_display}</td>
                        <td>{formatted_date}</td>
                        <td>{remaining_stock_display}</td>
                    </tr>''')

                f.write(f'''
                </tbody>
            </table>
        </div>
        
        <div class="section">
            <h3 class="section-title">RÉSUMÉ DES VENTES PAR PRODUIT</h3>
''')

                if not daily_sales:
                    f.write("            <p>Aucune vente à résumer.</p>\n")
                else:
                    for name, data in daily_sales.items():
                        f.write(f'''
            <div class="summary-item">
                <span>{name}: {data['quantity']} vendu(s), {data['remaining']} restant(s)</span>
            </div>''')

                    f.write(f'''
            <div class="summary-item summary-total">
                <span>Chiffre d'affaires total:</span>
                <span>{total_revenue:.2f} FCFA</span>
            </div>
            <div class="summary-item summary-total">
                <span>Bénéfice total:</span>
                <span>{total_profit:.2f} FCFA</span>
            </div>''')

                f.write(f'''
        </div>
    </div>
</body>
</html>
''')

            # Ouvrir le fichier HTML dans le navigateur par défaut
            if os.name == 'nt': os.startfile(report_filename)
            else:
                import subprocess
                opener = "open" if sys.platform == "darwin" else "xdg-open"
                subprocess.call([opener, report_filename])
                
        except Exception as e:
            Messagebox.show_error(f"Une erreur est survenue : {e}", "Erreur d'exportation HTML", parent=self.admin_frame)

if __name__ == "__main__":
    import logging
    logging.basicConfig(filename='app_error.log', level=logging.DEBUG, 
                        format='%(asctime)s %(levelname)s %(name)s %(message)s',
                        filemode='w') # Overwrite log file each time
    try:
        app = StockManagerApp() # Lancement de l'application
        app.mainloop()
    except Exception as e:
        logging.exception("An error occurred in the application:")
        # Also print to stderr, just in case it's visible somewhere
        import sys
        print(f"FATAL ERROR: {e}", file=sys.stderr)
        # Show a simple native tkinter error box as a last resort
        import tkinter as tk
        root = tk.Tk()
        root.withdraw() # hide the main window
        tk.messagebox.showerror("Fatal Error", f"An unexpected error occurred: {e}\n\nCheck app_error.log for details.")
        root.destroy()