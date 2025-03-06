import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from caisse import Caisse
from datetime import datetime, timedelta
from openpyxl import load_workbook
import json
import os
from tkcalendar import Calendar
import shutil
from PIL import Image, ImageTk
import subprocess
import sys

class CaisseGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("CAFE ZAID - Système de Caisse")
        
        # Initialize Caisse instance
        self.caisse = Caisse()
        
        # Center main window
        self.center_window(root, 1200, 800)
        
        # Add these lines to track windows and session
        self.login_window = None
        self.admin_window = None
        self.is_logged_in = False
        self.bot_process = None  # Track bot process
        
        # Configuration de la fenêtre
        self.root.configure(bg='lightgray')
        
        # Frame principale
        self.main_frame = ttk.Frame(self.root)
        self.main_frame.pack(expand=True, fill='both', padx=10, pady=10)
        
        # Create storage directories for images
        self.images_dir = "images"
        self.famille_images_dir = os.path.join(self.images_dir, "familles")
        self.article_images_dir = os.path.join(self.images_dir, "articles")
        
        # Create directories if they don't exist
        for directory in [self.images_dir, self.famille_images_dir, self.article_images_dir]:
            if not os.path.exists(directory):
                os.makedirs(directory)
        
        # Création des sections
        self.create_header()
        self.create_menu_section()
        self.create_order_section()
        self.create_buttons()

        # Raccourcis clavier
        self.root.bind('<F2>', lambda e: self.imprimer_addition())
        self.root.bind('<F3>', lambda e: self.solder_commande())
        self.root.bind('<Delete>', lambda e: self.supprimer_article())
        self.root.bind('<Escape>', lambda e: self.annuler_commande())
        
        # Bind window close event
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

        self.current_user = None
        self.max_tentatives = 3  # Nombre maximum de tentatives
        
        # Load users from file
        self.load_users()
        
        # Commencer par la connexion
        self.show_login()

    def on_closing(self):
        """Handle application closing"""
        try:
            if self.bot_process and self.bot_process.poll() is None:
                self.bot_process.terminate()
        except:
            pass
        self.root.destroy()

    def load_users(self):
        if os.path.exists("users.json"):
            with open("users.json", "r") as file:
                self.users = json.load(file)
        else:
            self.users = {
                "ADMIN": {"password": "admin123", "role": "admin", "tentatives": 0}
            }

    def save_users(self):
        """Sauvegarde les utilisateurs dans le fichier JSON"""
        try:
            with open("users.json", "w", encoding='utf-8') as file:
                json.dump(self.users, file, indent=4, ensure_ascii=False)
        except Exception as e:
            tk.messagebox.showerror("Erreur", f"Erreur lors de la sauvegarde des utilisateurs: {str(e)}")

    def show_login(self):
        """Affiche la fenêtre de connexion avec un design moderne"""
        # Reset user interface first
        self.current_user = None
        self.is_logged_in = False
        self.update_interface_for_user()
        
        # Prevent multiple login windows
        if self.login_window is not None:
            if self.login_window.winfo_exists():
                self.login_window.lift()
                self.login_window.focus_force()
                return
            self.login_window = None

        # Create new login window
        self.login_window = tk.Toplevel(self.root)
        self.login_window.title("Connexion RFID")
        self.center_window(self.login_window, 400, 500)
        
        # Center window
        self.login_window.transient(self.root)
        self.login_window.grab_set()
        
        # Prevent closing with X button
        self.login_window.protocol("WM_DELETE_WINDOW", lambda: None)
        
        # Main container with modern styling
        main_frame = ttk.Frame(self.login_window, padding=30)
        main_frame.pack(expand=True, fill='both')
        
        # Title section with icon
        title_frame = ttk.Frame(main_frame)
        title_frame.pack(fill='x', pady=(0, 30))
        
        # RFID Icon (you can replace with your own icon)
        icon_label = ttk.Label(title_frame, 
                              text="🔑",  # RFID key emoji
                              font=('Arial', 48))
        icon_label.pack(pady=(0, 20))
        
        # Title
        ttk.Label(title_frame,
                 text="CAFE ZAID - Connexion RFID",
                 font=('Arial', 18, 'bold'),
                 foreground='#2c3e50').pack()
        
        # Subtitle
        ttk.Label(title_frame,
                 text="Veuillez scanner votre carte",
                 font=('Arial', 12),
                 foreground='#7f8c8d').pack(pady=5)
        
        # RFID input section
        input_frame = ttk.Frame(main_frame)
        input_frame.pack(fill='x', pady=20)
        
        # RFID Code field with modern styling
        rfid_var = tk.StringVar()
        rfid_entry = ttk.Entry(input_frame,
                              textvariable=rfid_var,
                              show="●",  # Use dots instead of asterisks
                              font=('Arial', 14),
                              width=25,
                              justify='center')
        rfid_entry.pack(pady=10)
        
        # Error message
        error_var = tk.StringVar()
        error_label = ttk.Label(input_frame,
                               textvariable=error_var,
                               foreground='#e74c3c',  # Red color
                               font=('Arial', 11),
                               wraplength=300)
        error_label.pack(pady=10)
        
        def verify_login():
            rfid_code = rfid_var.get()
            # Find user by password
            username = None
            user = None
            for uname, udata in self.users.items():
                if udata["password"] == rfid_code:
                    username = uname
                    user = udata
                    break
            
            if user:
                self.is_logged_in = True
                self.current_user = {
                    "username": username,
                    "role": user["role"]
                }
                self.login_window.destroy()
                self.login_window = None
                self.update_interface_for_user()
            else:
                error_var.set("❌ Code RFID non reconnu")
                rfid_var.set("")
                rfid_entry.focus()
        
        def on_enter(event):
            verify_login()
        
        # Bind Enter key
        rfid_entry.bind('<Return>', on_enter)
        
        # Status indicator
        status_frame = ttk.Frame(main_frame)
        status_frame.pack(fill='x', pady=20)
        
        ttk.Label(status_frame,
                 text="🔵 En attente de scan...",
                 font=('Arial', 11),
                 foreground='#3498db').pack()
        
        # Give focus to RFID field
        rfid_entry.focus()

    def update_interface_for_user(self):
        """Met à jour l'interface selon le rôle de l'utilisateur"""
        # Clear existing user info
        if hasattr(self, 'user_frame'):
            for widget in self.user_frame.winfo_children():
                widget.destroy()
        
        if self.current_user:
            # User info container
            user_container = ttk.Frame(self.user_frame)
            user_container.pack(side='right', padx=10)
            
            # Buttons frame
            buttons_frame = ttk.Frame(user_container)
            buttons_frame.pack(side='top', fill='x', pady=(0, 5))
            
            # Button style configuration
            button_style = {
                'font': ('Arial', 12, 'bold'),
                'height': 2,
                'relief': 'groove',
                'borderwidth': 2,
                'cursor': 'hand2'
            }
            
            # Home button (Blue)
            tk.Button(buttons_frame,
                     text="🏠 ACCUEIL",
                     bg='#007bff',
                     fg='white',
                     activebackground='#0056b3',
                     activeforeground='white',
                     command=self.retour_accueil,
                     **button_style).pack(side='left', padx=5)
            
            # Sales button (Green)
            tk.Button(buttons_frame,
                     text="📊 MES VENTES",
                     bg='#28a745',
                     fg='white',
                     activebackground='#218838',
                     activeforeground='white',
                     command=self.show_user_sales,
                     **button_style).pack(side='left', padx=5)
            
            # Logout button (Red)
            tk.Button(buttons_frame,
                     text="🚪 DÉCONNEXION",
                     bg='#dc3545',
                     fg='white',
                     activebackground='#c82333',
                     activeforeground='white',
                     command=self.logout,
                     **button_style).pack(side='left', padx=5)
            
            # User info with icon and name
            user_info = ttk.Frame(user_container)
            user_info.pack(fill='x')
            
            ttk.Label(user_info, text="👤", font=('Arial', 14)).pack(side='left', padx=(0, 5))
            ttk.Label(user_info, 
                     text=self.current_user['username'],
                     style='User.TLabel').pack(side='left')
            
            # Role label
            role_text = "Administrateur" if self.current_user["role"] == "admin" else "Utilisateur"
            ttk.Label(user_container, 
                     text=role_text,
                     style='Role.TLabel').pack(side='left')
            
            # Admin button if admin
            if self.current_user["role"] == "admin":
                tk.Button(user_container,
                          text="⚙️ ADMINISTRATION",
                          font=('Arial', 12, 'bold'),
                          bg='#6c757d',  # Gray background
                          fg='white',
                          relief='raised',
                          borderwidth=2,
                          padx=15,
                          pady=8,
                          activebackground='#5a6268',  # Darker gray when clicked
                          activeforeground='white',
                          cursor='hand2',
                          command=self.ouvrir_admin_panel).pack(side='right', padx=5)

        # Start Telegram bot if user is admin
        if self.current_user and self.current_user.get("role") == "admin":
            self.start_telegram_bot()

    def start_telegram_bot(self):
        """Start the Telegram bot if not already running"""
        try:
            # Check if bot is already running
            if self.bot_process and self.bot_process.poll() is None:
                return  # Bot is already running
                
            # Get bot token
            token = self.load_bot_token()
            if not token or token == "YOUR_BOT_TOKEN":
                print("Bot token not configured, skipping auto-start")
                return
                
            # Start the bot in a separate process
            self.bot_process = subprocess.Popen(
                [sys.executable, "telegram_bot.py"],
                creationflags=subprocess.CREATE_NEW_CONSOLE if os.name == 'nt' else 0
            )
            print("Telegram bot started automatically")
            
        except Exception as e:
            print(f"Error starting Telegram bot: {str(e)}")

    def logout(self):
        """Déconnecte l'utilisateur directement"""
        # Reset current command if any
        if self.caisse.commande_courante:
            if tk.messagebox.askyesno("Commande en cours", 
                "Une commande est en cours. Voulez-vous l'annuler ?"):
                self.caisse.nouvelle_commande()
                self.update_order_display()
            else:
                return
        
        # Reset login state
        self.is_logged_in = False
        self.current_user = None
        
        # Close admin window if open
        if self.admin_window and self.admin_window.winfo_exists():
            self.admin_window.destroy()
            self.admin_window = None
        
        # Show login window
        self.show_login()

    def retour_accueil(self):
        """Retourne à l'écran d'accueil"""
        # Reset current command
        if self.caisse.commande_courante:
            if tk.messagebox.askyesno("Commande en cours", 
                "Une commande est en cours. Voulez-vous l'annuler ?"):
                self.caisse.nouvelle_commande()
                self.update_order_display()
            else:
                return
        
        # Close admin window if open
        if self.admin_window and self.admin_window.winfo_exists():
            self.admin_window.destroy()
            self.admin_window = None
        
        # Reset display to initial state
        self.afficher_articles(next(iter(self.caisse.categories["LES FAMILLES"])))

    def create_header(self):
        """Crée l'en-tête de l'application avec logo, nom, horloge et date"""
        # Load current settings
        settings = self.load_settings()
        
        # Clear any existing header
        if hasattr(self, 'header_frame'):
            self.header_frame.destroy()
        
        self.header_frame = ttk.Frame(self.main_frame)
        self.header_frame.pack(fill='x', pady=(0, 10))
        
        # Left side - Logo and Name
        logo_frame = ttk.Frame(self.header_frame)
        logo_frame.pack(side='left', padx=10)
        
        # Load and display logo if exists
        logo_path = settings.get('logo_path', '')
        if logo_path and os.path.exists(logo_path):
            try:
                # Load and resize logo
                logo_image = Image.open(logo_path)
                logo_image = logo_image.resize((50, 50), Image.Resampling.LANCZOS)
                logo_photo = ImageTk.PhotoImage(logo_image)
                
                # Keep reference to prevent garbage collection
                self.logo_photo = logo_photo
                
                # Display logo
                logo_label = ttk.Label(logo_frame, image=logo_photo)
                logo_label.pack(side='left', padx=(0, 10))
            except Exception as e:
                print(f"Error loading logo: {e}")
        
        # Café name with custom font
        cafe_name = settings.get('cafe_name', 'CAFE ZAID')
        ttk.Label(logo_frame, 
                 text=cafe_name,
                 style='CafeName.TLabel').pack(side='left')
        
        # Style for café name
        style = ttk.Style()
        style.configure('CafeName.TLabel', 
                       font=('Arial', 24, 'bold'),
                       foreground='#333333')
        
        # Center - Clock and Date
        time_frame = ttk.Frame(self.header_frame)
        time_frame.pack(side='left', expand=True)
        
        # Style for clock and date
        style.configure('Clock.TLabel', 
                       font=('Arial', 14, 'bold'),
                       foreground='#333333')
        style.configure('Date.TLabel', 
                       font=('Arial', 12),
                       foreground='#666666')
        
        # Clock label
        self.clock_label = ttk.Label(time_frame, style='Clock.TLabel')
        self.clock_label.pack(pady=(0, 2))
        
        # Date label
        self.date_label = ttk.Label(time_frame, style='Date.TLabel')
        self.date_label.pack()
        
        # Start clock update
        self.update_clock()
        
        # Right side - User info and total sales
        self.user_frame = ttk.Frame(self.header_frame)
        self.user_frame.pack(side='right')
        
        # Add total sales button
        def show_user_sales():
            if not self.current_user:
                return
            
            try:
                total_ventes = 0
                total_articles = 0
                
                # Get today's date
                today = datetime.now().strftime("%Y%m%d")
                ventes_file = self.caisse.get_sales_file_for_date(today)
                
                if os.path.exists(ventes_file):
                    wb = load_workbook(ventes_file)
                    ws = wb.active
                    
                    for row in ws.iter_rows(min_row=2):
                        # Check if sale is from current user
                        if len(row) > 6 and row[6].value == self.current_user["username"]:
                            total_ventes += float(row[3].value)  # Prix
                            total_articles += 1
                
                # Show sales info in a dialog
                info_text = f"""
Ventes de {self.current_user['username']}

Total du jour: {total_ventes:.2f} MAD
Nombre d'articles: {total_articles}

Date: {datetime.now().strftime('%d/%m/%Y')}
                """
                
                tk.messagebox.showinfo("Récapitulatif des ventes", info_text)
                
            except Exception as e:
                tk.messagebox.showerror("Erreur", f"Erreur lors de la lecture des ventes: {str(e)}")
        
        # Add sales button to user frame
        sales_btn = ttk.Button(self.user_frame,
                              text="📊 Mes ventes",
                              command=show_user_sales,
                              style='Action.TButton')
        sales_btn.pack(side='bottom', pady=5)

    def update_clock(self):
        """Met à jour l'horloge et la date"""
        now = datetime.now()
        
        # Update time - 24 hour format
        time_string = now.strftime("%H:%M:%S")
        self.clock_label.config(text=time_string)
        
        # Update date - full format
        date_string = now.strftime("%A %d %B %Y")
        self.date_label.config(text=date_string)
        
        # Schedule next update
        self.root.after(1000, self.update_clock)

    def create_menu_section(self):
        """Crée la section menu avec un design moderne"""
        # Main container with white background
        menu_frame = ttk.Frame(self.main_frame)
        menu_frame.pack(side='left', fill='both', expand=True, padx=(20, 20))
        
        # Create main frame for families with custom title and border
        main_families_frame = tk.Frame(menu_frame, bg='white', relief='ridge', bd=2)
        main_families_frame.pack(fill='x', pady=10)
        
        # Create title frame with gradient-like effect
        title_frame = tk.Frame(main_families_frame, bg='#2c3e50', height=40)
        title_frame.pack(fill='x')
        
        # Menu title with icon
        title_label = tk.Label(title_frame,
                              text="🍽️ MENU",
                              font=('Arial', 16, 'bold'),
                              fg='white',
                              bg='#2c3e50',
                              pady=8)
        title_label.pack()
        
        # Families section inside the main frame
        families_frame = ttk.Frame(main_families_frame)
        families_frame.pack(fill='x', padx=10, pady=10)
        
        # Articles section
        self.articles_frame = ttk.Frame(menu_frame)
        self.articles_frame.pack(fill='both', expand=True, pady=10)
        
        # Button dimensions
        button_width = 150
        button_height = 80
        
        # Style for family buttons
        family_button_style = {
            'font': ('Arial', 11),
            'relief': 'solid',
            'borderwidth': 1,
            'cursor': 'hand2',
            'bg': 'white',
            'fg': '#333333',
            'activebackground': '#f8f9fa'
        }
        
        # Create grid of family buttons
        row = 0
        col = 0
        max_cols = 4
        
        for famille, data in self.caisse.categories["LES FAMILLES"].items():
            # Create button frame with border
            btn_frame = ttk.Frame(families_frame)
            btn_frame.grid(row=row, column=col, padx=3, pady=3)
            
            # Create white background frame
            bg_frame = tk.Frame(btn_frame, bg='white', padx=1, pady=1)
            bg_frame.pack(expand=True, fill='both')
            
            # Try to load family image
            photo = None
            if isinstance(data, dict) and "photo" in data and data["photo"]:
                try:
                    image = Image.open(data["photo"])
                    image.thumbnail((button_width-20, button_height-30))
                    photo = ImageTk.PhotoImage(image)
                except Exception as e:
                    print(f"Error loading family image: {e}")
            
            # Create button with image and text
            btn = tk.Button(bg_frame,
                           text=famille,
                           image=photo if photo else None,
                           compound='top' if photo else 'center',
                           width=button_width,
                           height=button_height,
                           command=lambda f=famille: self.afficher_articles(f),
                           **family_button_style)
            btn.image = photo
            btn.pack(expand=True, fill='both')
            
            # Update grid position
            col += 1
            if col >= max_cols:
                col = 0
                row += 1

    def create_text_only_button(self, parent, article, prix, width, height):
        """Crée un bouton sans image avec un design moderne"""
        return tk.Button(parent,
                        text=f"{article}\n{prix:.2f} MAD",
                        font=('Arial', 13, 'bold'),
                        bg='white',
                        fg='#2c3e50',  # Dark blue text
                        relief='raised',
                        borderwidth=1,
                        width=width,
                        height=height,
                        cursor='hand2',
                        activebackground='#e8f0fe',  # Light blue when clicked
                        command=lambda: self.ajouter_article_prix(article, prix))

    def afficher_articles(self, famille):
        """Affiche les articles d'une famille avec un design moderne"""
        # Clear current articles
        for widget in self.articles_frame.winfo_children():
            widget.destroy()
        
        # Create main frame for articles with custom title and border
        main_articles_frame = tk.Frame(self.articles_frame, bg='white', relief='ridge', bd=2)
        main_articles_frame.pack(fill='both', expand=True, pady=10)
        
        # Create title frame with gradient-like effect
        title_frame = tk.Frame(main_articles_frame, bg='#2c3e50', height=40)
        title_frame.pack(fill='x')
        
        # Articles title with icon
        title_label = tk.Label(title_frame,
                              text=f"🛍️ {famille}",
                              font=('Arial', 16, 'bold'),
                              fg='white',
                              bg='#2c3e50',
                              pady=8)
        title_label.pack()
        
        # Articles grid container
        articles_container = ttk.Frame(main_articles_frame)
        articles_container.pack(fill='both', expand=True, padx=10, pady=10)
        
        # Get articles for this famille
        articles = self.caisse.categories["LES FAMILLES"][famille].get("articles", {})
        
        # Create grid of article buttons
        row = 0
        col = 0
        max_cols = 3
        
        # Button dimensions
        button_width = 200
        button_height = 100
        
        # Button style for articles
        button_style = {
            'font': ('Arial', 11),
            'relief': 'solid',
            'borderwidth': 1,
            'cursor': 'hand2',
            'bg': 'white',
            'fg': '#333333',
            'activebackground': '#f8f9fa'
        }
        
        for article, details in articles.items():
            # Create button frame with border
            btn_frame = ttk.Frame(articles_container)
            btn_frame.grid(row=row, column=col, padx=3, pady=3)
            
            # Create white background frame
            bg_frame = tk.Frame(btn_frame, bg='white', padx=1, pady=1)
            bg_frame.pack(expand=True, fill='both')
            
            # Get price
            prix = details.get('prix', 0) if isinstance(details, dict) else float(details)
            
            # Try to load article image
            photo = None
            if isinstance(details, dict) and "photo" in details and details["photo"]:
                try:
                    image = Image.open(details["photo"])
                    image.thumbnail((button_width-20, button_height-40))
                    photo = ImageTk.PhotoImage(image)
                except Exception as e:
                    print(f"Error loading article image: {e}")
            
            # Create button with image and text
            btn = tk.Button(bg_frame,
                           text=f"{article}\n{prix:.2f} MAD",
                           image=photo if photo else None,
                           compound='top' if photo else 'center',
                           width=button_width,
                           height=button_height,
                           command=lambda a=article, p=prix: self.ajouter_article_prix(a, p),
                           **button_style)
            btn.image = photo
            btn.pack(expand=True, fill='both')
            
            # Update grid position
            col += 1
            if col >= max_cols:
                col = 0
                row += 1

    def ajouter_article_prix(self, article, prix):
        """Ajoute un article avec son prix à la commande"""
        self.caisse.commande_courante.append({
            'article': article,
            'prix': prix
        })
        self.update_order_display()

    def create_order_section(self):
        """Crée la section commande avec un meilleur design"""
        # Main order frame with border
        order_frame = ttk.Frame(self.main_frame, relief='groove', borderwidth=2)
        order_frame.pack(fill='both', expand=True, pady=(10, 0), padx=20)
        
        # Title with background
        title_frame = ttk.Frame(order_frame, style='Title.TFrame')
        title_frame.pack(fill='x')
        
        style = ttk.Style()
        style.configure('Title.TFrame', background='#f0f0f0')
        style.configure('Title.TLabel', 
                       font=('Arial', 12, 'bold'),
                       background='#f0f0f0',
                       padding=5)
        
        ttk.Label(title_frame, 
                 text="COMMANDE EN COURS",
                 style='Title.TLabel').pack(side='left', padx=10)
        
        # List frame with scrollbar
        list_frame = ttk.Frame(order_frame)
        list_frame.pack(fill='both', expand=True, padx=5, pady=5)
        
        # Scrollbar
        scrollbar = ttk.Scrollbar(list_frame)
        scrollbar.pack(side='right', fill='y')
        
        # Order list with better styling
        self.order_list = tk.Listbox(list_frame, 
                                    height=8,  # Reduced height
                                    font=('Arial', 11),
                                    selectmode='single',
                                    activestyle='none',
                                    bg='white',
                                    fg='black',
                                    selectbackground='#0078d7',
                                    selectforeground='white',
                                    yscrollcommand=scrollbar.set)
        self.order_list.pack(side='left', fill='both', expand=True)
        scrollbar.config(command=self.order_list.yview)
        
        # Create button container for both delete and clear buttons
        buttons_frame = ttk.Frame(order_frame)
        buttons_frame.pack(fill='x', pady=5)
        
        # Button style
        button_style = {
            'font': ('Arial', 11, 'bold'),
            'relief': 'flat',
            'padx': 20,
            'pady': 8,
            'cursor': 'hand2'
        }
        
        # Delete button with icon
        tk.Button(buttons_frame,
                  text="🗑️ Supprimer Article",
                  bg='#e74c3c',  # Red background
                  fg='white',
                  activebackground='#c0392b',  # Darker red when clicked
                  activeforeground='white',
                  command=self.supprimer_article,
                  **button_style).pack(side='left', expand=True, padx=5)
        
        # Clear button with icon
        tk.Button(buttons_frame,
                  text="🧹 Effacer Tout",
                  bg='#95a5a6',  # Gray background
                  fg='white',
                  activebackground='#7f8c8d',  # Darker gray when clicked
                  activeforeground='white',
                  command=self.effacer_commande,
                  **button_style).pack(side='left', expand=True, padx=5)
        
        # Bottom frame for total
        bottom_frame = ttk.Frame(order_frame)
        bottom_frame.pack(fill='x', padx=10, pady=5)
        
        # Total section
        ttk.Label(bottom_frame, 
                 text="TOTAL NET:",
                 font=('Arial', 12, 'bold')).pack(side='right', padx=(0, 5))
        
        # Store total_label as class attribute
        self.total_label = ttk.Label(bottom_frame, 
                                    text="0.00 MAD",
                                    font=('Arial', 14, 'bold'))
        self.total_label.pack(side='right')

    def create_buttons(self):
        """Crée les boutons de contrôle avec fond noir"""
        # Main container with black background
        btn_container = tk.Frame(self.main_frame, bg='black')
        btn_container.pack(side='bottom', fill='x', padx=20, pady=10)
        
        # Button style configuration
        button_style = {
            'font': ('Arial', 18, 'bold'),
            'width': 25,
            'height': 3,
            'relief': 'raised',
            'borderwidth': 3,
            'cursor': 'hand2',
            'padx': 20,
            'pady': 10
        }
        
        # Solder button (Bright Green)
        tk.Button(btn_container,
                  text="💰 SOLDER (F3)",
                  bg='#009933',  # Brighter green
                  fg='white',
                  activebackground='#006622',
                  activeforeground='white',
                  command=self.solder_commande,
                  **button_style).pack(expand=True, pady=15)

    def imprimer_addition(self):
        if not self.caisse.commande_courante:
            tk.messagebox.showwarning("Attention", "Aucun article dans la commande")
            return
            
        addition = f"\n{'='*40}\n"
        addition += "CAFE ZAID - Addition\n"
        addition += f"{'='*40}\n"
        for item in self.caisse.commande_courante:
            addition += f"{item['article']} - {item['prix']} MAD\n"
        addition += f"{'='*40}\n"
        addition += f"Total: {self.caisse.calculer_total():.2f} MAD\n"
        addition += f"{'='*40}\n"
        
        tk.messagebox.showinfo("Addition", addition)

    def solder_commande(self):
        """Solde la commande avec options d'impression"""
        if not self.caisse.commande_courante:
            tk.messagebox.showwarning("Attention", "Aucun article dans la commande")
            return
        
        # Create popup menu
        popup = tk.Toplevel(self.root)
        popup.title("Options de Paiement")
        popup.geometry("300x200")
        popup.transient(self.root)
        popup.grab_set()
        
        # Style
        style = ttk.Style()
        style.configure('Option.TButton', 
                       font=('Arial', 12),
                       padding=10)
        
        # Frame for buttons
        btn_frame = ttk.Frame(popup, padding="20")
        btn_frame.pack(expand=True, fill='both')
        
        def solder_avec_ticket():
            try:
                if self.caisse.enregistrer_vente(utilisateur=self.current_user["username"]):
                    # Print ticket
                    self.imprimer_addition()
                    # Clear command
                    self.caisse.nouvelle_commande()
                    self.update_order_display()
                    popup.destroy()
                    tk.messagebox.showinfo("Succès", "Commande soldée avec ticket !")
                    
                    # Reset login
                    self.is_logged_in = False
                    self.current_user = None
                    self.show_login()
            except Exception as e:
                tk.messagebox.showerror("Erreur", f"Erreur lors de l'enregistrement: {str(e)}")
        
        def solder_sans_ticket():
            try:
                if self.caisse.enregistrer_vente(utilisateur=self.current_user["username"]):
                    # Just clear command without printing
                    self.caisse.nouvelle_commande()
                    self.update_order_display()
                    popup.destroy()
                    tk.messagebox.showinfo("Succès", "Commande soldée sans ticket !")
                    
                    # Reset login
                    self.is_logged_in = False
                    self.current_user = None
                    self.show_login()
            except Exception as e:
                tk.messagebox.showerror("Erreur", f"Erreur lors de l'enregistrement: {str(e)}")
        
        # Add buttons
        ttk.Button(btn_frame,
                   text="Solder avec Ticket",
                   style='Option.TButton',
                   command=solder_avec_ticket).pack(fill='x', pady=5)
        
        ttk.Button(btn_frame,
                   text="Solder sans Ticket",
                   style='Option.TButton',
                   command=solder_sans_ticket).pack(fill='x', pady=5)
        
        ttk.Button(btn_frame,
                   text="Annuler",
                   style='Option.TButton',
                   command=popup.destroy).pack(fill='x', pady=5)

    def annuler_commande(self):
        """Annule la commande en cours"""
        if tk.messagebox.askyesno("Confirmation", "Voulez-vous vraiment annuler la commande ?"):
            self.caisse.nouvelle_commande()
            self.update_order_display()

    def supprimer_article(self):
        selection = self.order_list.curselection()
        if not selection:
            tk.messagebox.showwarning("Attention", "Veuillez sélectionner un article à supprimer")
            return
        
        index = selection[0]
        del self.caisse.commande_courante[index]
        self.update_order_display()

    def update_order_display(self):
        """Met à jour l'affichage de la commande"""
        try:
            # Clear the order display
            for widget in self.order_list.winfo_children():
                widget.destroy()
            
            # Recalculate total
            total = 0
            row = 0
            
            # Add each item
            for item in self.caisse.commande_courante:
                article = item['article']
                prix = item['prix']
                total += prix
                
                # Create item frame
                item_frame = ttk.Frame(self.order_list)
                item_frame.pack(fill='x', pady=2)
                
                # Article name and price
                ttk.Label(item_frame, text=article).pack(side='left', padx=5)
                ttk.Label(item_frame, text=f"{prix:.2f} MAD").pack(side='right', padx=5)
                
                row += 1
            
            # Update total if the label exists and is valid
            if hasattr(self, 'total_label') and self.total_label.winfo_exists():
                self.total_label.config(text=f"{total:.2f} MAD")
            else:
                # Recreate total label if it doesn't exist
                self.total_label = ttk.Label(self.order_frame, text=f"{total:.2f} MAD", 
                                           font=('Helvetica', 14, 'bold'))
                self.total_label.pack(side='bottom', pady=10)
                
        except Exception as e:
            print(f"Erreur lors de la mise à jour de l'affichage: {str(e)}")
            # You might want to show an error message to the user here
            messagebox.showerror("Erreur", 
                               "Erreur lors de la mise à jour de l'affichage de la commande")

    def ouvrir_admin_panel(self):
        """Ouvre le panneau d'administration avec un design moderne"""
        if self.current_user["role"] != "admin":
            tk.messagebox.showerror("Erreur", "Accès non autorisé")
            return

        # Create new admin window with better styling
        self.admin_window = tk.Toplevel(self.root)
        self.admin_window.title("Panneau d'Administration")
        self.center_window(self.admin_window, 1200, 800)
        
        # Style configuration
        style = ttk.Style()
        style.configure('Admin.TNotebook', 
                       background='#2c3e50',
                       padding=5)
        style.configure('Admin.TFrame', 
                       background='#f8f9fa')  # Light gray background
        style.configure('Admin.TLabel', 
                       font=('Arial', 12),
                       padding=5)
        style.configure('Admin.TButton',
                       font=('Arial', 11, 'bold'),
                       padding=10)
        
        # Create notebook with modern styling
        notebook = ttk.Notebook(self.admin_window, style='Admin.TNotebook')
        notebook.pack(expand=True, fill='both', padx=20, pady=20)
        
        # Create tabs with icons and better styling
        settings_tab = ttk.Frame(notebook, style='Admin.TFrame')
        user_tab = ttk.Frame(notebook, style='Admin.TFrame')
        article_tab = ttk.Frame(notebook, style='Admin.TFrame')
        journal_tab = ttk.Frame(notebook, style='Admin.TFrame')
        
        # Add tabs with icons and better spacing
        notebook.add(settings_tab, text=" ⚙️  Paramètres  ")
        notebook.add(user_tab, text="   Utilisateurs  ")
        notebook.add(article_tab, text=" 🏪  Articles  ")
        notebook.add(journal_tab, text=" 📊  Journal  ")
        
        # Add title and separator to each tab
        for tab, title in [
            (settings_tab, "PARAMÈTRES"),
            (user_tab, "UTILISATEURS"),
            (article_tab, "ARTICLES"),
            (journal_tab, "JOURNAL")
        ]:
            header = ttk.Frame(tab, style='Admin.TFrame')
            header.pack(fill='x', padx=20, pady=10)
            
            ttk.Label(header,
                     text=title,
                     font=('Arial', 18, 'bold'),
                     foreground='#2c3e50').pack(pady=10)
            
            ttk.Separator(tab, orient='horizontal').pack(fill='x', padx=20)
            
            # Add content container
            content = ttk.Frame(tab, style='Admin.TFrame')
            content.pack(fill='both', expand=True, padx=20, pady=20)
        
        # Initialize each tab with modern styling
        self.creer_parametres(settings_tab)
        self.creer_gestionnaire_utilisateurs(user_tab)
        self.creer_gestionnaire_articles(article_tab)
        self.creer_journal_ventes(journal_tab)
        
        # Add footer with close button
        footer = ttk.Frame(self.admin_window, style='Admin.TFrame')
        footer.pack(fill='x', side='bottom', padx=20, pady=10)
        
        tk.Button(footer,
                  text="Fermer",
                  font=('Arial', 12, 'bold'),
                  bg='#dc3545',  # Red
                  fg='white',
                  relief='flat',
                  padx=20,
                  pady=8,
                  activebackground='#c82333',
                  activeforeground='white',
                  cursor='hand2',
                  command=self.admin_window.destroy).pack(side='right')

    def create_image_preview(self, parent, width=200, height=200, text="Photo"):
        """Crée un cadre stylisé pour la prévisualisation d'image"""
        # Create frame with border and background
        preview_frame = ttk.LabelFrame(parent, text=text)
        preview_frame.pack(padx=10, pady=5)
        
        # Create preview area with modern styling
        preview_label = tk.Label(preview_frame,
                               width=width,
                               height=height,
                               bg='#f8f9fa',  # Light gray background
                               relief='groove',
                               borderwidth=2)
        preview_label.pack(padx=10, pady=10)
        
        # Add upload button with modern style
        button_frame = ttk.Frame(preview_frame)
        button_frame.pack(fill='x', padx=10, pady=5)
        
        upload_button = tk.Button(button_frame,
                                text="🖼️ Choisir Image",
                                font=('Arial', 11, 'bold'),
                                bg='#6c757d',  # Gray
                                fg='white',
                                activebackground='#5a6268',
                                activeforeground='white',
                                relief='flat',
                                padx=15,
                                pady=8,
                                cursor='hand2')
        upload_button.pack(pady=5)
        
        # Add image info label
        info_label = ttk.Label(preview_frame,
                              text="Aucune image",
                              font=('Arial', 10),
                              foreground='#6c757d')
        info_label.pack(pady=(0, 5))
        
        return preview_label, upload_button, info_label

    def update_preview(self, preview_label, info_label, image_path):
        """Met à jour la prévisualisation avec une nouvelle image"""
        try:
            if image_path and os.path.exists(image_path):
                # Open and resize image
                image = Image.open(image_path)
                image.thumbnail((200, 200))  # Resize while maintaining aspect ratio
                
                # Create PhotoImage
                photo = ImageTk.PhotoImage(image)
                preview_label.configure(image=photo)
                preview_label.image = photo  # Keep reference
                
                # Update info
                size = os.path.getsize(image_path) / 1024  # Convert to KB
                info_label.configure(text=f"{image.size[0]}x{image.size[1]} px • {size:.1f} KB")
            else:
                # Reset preview
                preview_label.configure(image="")
                info_label.configure(text="Aucune image")
        except Exception as e:
            tk.messagebox.showerror("Erreur", f"Erreur de chargement: {str(e)}")

    def creer_parametres(self, parent):
        """Crée l'onglet des paramètres"""
        settings_frame = ttk.Frame(parent, padding="10")
        settings_frame.pack(fill='both', expand=True)

        # Café settings section
        cafe_frame = ttk.LabelFrame(settings_frame, text="Informations du Café", padding=10)
        cafe_frame.pack(fill='x', pady=(0, 10))

        # Café name
        name_frame = ttk.Frame(cafe_frame)
        name_frame.pack(fill='x', pady=5)
        ttk.Label(name_frame, text="Nom du café:").pack(side='left', padx=(0, 10))
        name_var = tk.StringVar(value=self.load_settings().get("cafe_name", "CAFE ZAID"))
        ttk.Entry(name_frame, textvariable=name_var, width=30).pack(side='left')

        # Logo selection
        logo_frame = ttk.Frame(cafe_frame)
        logo_frame.pack(fill='x', pady=5)
        ttk.Label(logo_frame, text="Logo:").pack(side='left', padx=(0, 10))
        logo_path_var = tk.StringVar(value=self.load_settings().get("logo_path", ""))
        ttk.Entry(logo_frame, textvariable=logo_path_var, width=40).pack(side='left', padx=(0, 10))
        ttk.Button(logo_frame, text="Parcourir", command=lambda: self.choose_logo(logo_path_var)).pack(side='left')

        # Telegram Bot Settings Section
        bot_frame = ttk.LabelFrame(settings_frame, text="Paramètres Telegram Bot", padding=10)
        bot_frame.pack(fill='x', pady=10)
        
        # Bot Token
        token_frame = ttk.Frame(bot_frame)
        token_frame.pack(fill='x', pady=5)
        ttk.Label(token_frame, text="Token Bot:").pack(side='left', padx=(0, 10))
        bot_token_var = tk.StringVar(value=self.load_bot_token())
        bot_token_entry = ttk.Entry(token_frame, textvariable=bot_token_var, width=40)
        bot_token_entry.pack(side='left', padx=(0, 10))
        
        # Auto-start option
        auto_start_var = tk.BooleanVar(value=self.load_settings().get("bot_auto_start", True))
        ttk.Checkbutton(token_frame, text="Démarrage automatique", 
                       variable=auto_start_var).pack(side='left', padx=10)
        
        def save_bot_settings():
            self.save_bot_token(bot_token_var.get())
            settings = self.load_settings()
            settings["bot_auto_start"] = auto_start_var.get()
            self.save_settings(settings)
            messagebox.showinfo("Succès", "Paramètres du bot sauvegardés!")
            
        ttk.Button(token_frame, text="Sauvegarder Token", command=save_bot_settings).pack(side='left')
        
        # Bot Status
        status_frame = ttk.Frame(bot_frame)
        status_frame.pack(fill='x', pady=5)
        ttk.Label(status_frame, text="Status Bot:").pack(side='left', padx=(0, 10))
        status_label = ttk.Label(status_frame, text="Non Connecté", foreground="red")
        status_label.pack(side='left', padx=(0, 10))
        
        def start_bot():
            if self.start_telegram_bot():
                status_label.config(text="En cours d'exécution", foreground="green")
                messagebox.showinfo("Succès", "Bot Telegram démarré!")
        
        def stop_bot():
            if self.bot_process and self.bot_process.poll() is None:
                self.bot_process.terminate()
                status_label.config(text="Non Connecté", foreground="red")
                messagebox.showinfo("Succès", "Bot Telegram arrêté!")
        
        ttk.Button(status_frame, text="Démarrer Bot", command=start_bot).pack(side='left', padx=5)
        ttk.Button(status_frame, text="Arrêter Bot", command=stop_bot).pack(side='left')

        # Backup settings section
        backup_frame = ttk.LabelFrame(settings_frame, text="Paramètres de Sauvegarde", padding=10)
        backup_frame.pack(fill='x', pady=10)

        # Auto-backup toggle
        backup_toggle_frame = ttk.Frame(backup_frame)
        backup_toggle_frame.pack(fill='x', pady=5)
        auto_backup_var = tk.BooleanVar(value=self.load_settings().get("auto_backup", True))
        ttk.Checkbutton(backup_toggle_frame, text="Sauvegarde automatique", variable=auto_backup_var).pack(side='left')

        # Backup interval
        interval_frame = ttk.Frame(backup_frame)
        interval_frame.pack(fill='x', pady=5)
        ttk.Label(interval_frame, text="Intervalle (heures):").pack(side='left', padx=(0, 10))
        interval_var = tk.StringVar(value=str(self.load_settings().get("backup_interval", 24)))
        ttk.Entry(interval_frame, textvariable=interval_var, width=10).pack(side='left')

        # Backup location
        location_frame = ttk.Frame(backup_frame)
        location_frame.pack(fill='x', pady=5)
        ttk.Label(location_frame, text="Emplacement:").pack(side='left', padx=(0, 10))
        location_var = tk.StringVar(value=self.load_settings().get("backup_location", "./backups"))
        ttk.Entry(location_frame, textvariable=location_var, width=40).pack(side='left', padx=(0, 10))
        ttk.Button(location_frame, text="Parcourir", 
                  command=lambda: self.choose_backup_location(location_var)).pack(side='left')

        # Save button
        save_frame = ttk.Frame(settings_frame)
        save_frame.pack(fill='x', pady=20)
        ttk.Button(save_frame, text="Sauvegarder tous les paramètres",
                  command=lambda: self.save_all_settings(
                      name_var.get(),
                      logo_path_var.get(),
                      auto_backup_var.get(),
                      interval_var.get(),
                      location_var.get()
                  )).pack(side='right', padx=5)
        ttk.Button(save_frame, text="Sauvegarde manuelle",
                  command=self.manual_backup).pack(side='right', padx=5)

        return settings_frame

    def load_bot_token(self):
        """Load the Telegram bot token from settings"""
        try:
            with open("settings.json", "r") as f:
                settings = json.load(f)
                return settings.get("bot_token", "YOUR_BOT_TOKEN")
        except:
            return "YOUR_BOT_TOKEN"

    def save_bot_token(self, token):
        """Save the Telegram bot token to settings"""
        try:
            with open("settings.json", "r") as f:
                settings = json.load(f)
            settings["bot_token"] = token
            with open("settings.json", "w") as f:
                json.dump(settings, f, indent=4)
            return True
        except Exception as e:
            messagebox.showerror("Erreur", f"Impossible de sauvegarder le token: {str(e)}")
            return False

    def creer_gestionnaire_utilisateurs(self, parent):
        """Crée l'interface de gestion des utilisateurs"""
        # Liste des utilisateurs
        list_frame = ttk.Frame(parent)
        list_frame.pack(fill='both', expand=True, padx=5, pady=5)

        columns = ('username', 'role')
        tree = ttk.Treeview(list_frame, columns=columns, show='headings')
        tree.heading('username', text='Utilisateur')
        tree.heading('role', text='Rôle')
        
        # Remplir la liste des utilisateurs
        for username, data in self.users.items():
            tree.insert('', 'end', values=(username, data['role']))

        tree.pack(fill='both', expand=True)
        
        # Boutons d'action
        btn_frame = ttk.Frame(parent)
        btn_frame.pack(fill='x', padx=5, pady=5)
        
        def ajouter_utilisateur():
            dialog = tk.Toplevel(parent)
            dialog.title("Nouvel Utilisateur")
            dialog.geometry("300x300")
            dialog.transient(parent)
            dialog.grab_set()
            
            # Frame pour le formulaire
            form_frame = ttk.Frame(dialog, padding="20")
            form_frame.pack(expand=True, fill='both')
            
            # Nom complet
            ttk.Label(form_frame, text="Nom complet:").pack(padx=5, pady=5)
            fullname_var = tk.StringVar()
            ttk.Entry(form_frame, textvariable=fullname_var).pack(padx=5, pady=5)
            
            # Code RFID
            ttk.Label(form_frame, text="Code RFID:").pack(padx=5, pady=5)
            password_var = tk.StringVar()
            ttk.Entry(form_frame, textvariable=password_var, show="*").pack(padx=5, pady=5)
            
            # Rôle
            role_var = tk.StringVar(value="user")
            ttk.Radiobutton(form_frame, text="Utilisateur", 
                          variable=role_var, value="user").pack()
            ttk.Radiobutton(form_frame, text="Administrateur", 
                          variable=role_var, value="admin").pack()
            
            def confirmer():
                fullname = fullname_var.get().strip()
                password = password_var.get().strip()
                
                if not fullname or not password:
                    tk.messagebox.showwarning("Erreur", "Veuillez remplir tous les champs")
                    return
                
                if fullname in self.users:
                    tk.messagebox.showwarning("Erreur", "Cet utilisateur existe déjà")
                    return
                
                # Ajouter le nouvel utilisateur
                self.users[fullname] = {
                    "password": password,
                    "role": role_var.get(),
                    "tentatives": 0
                }
                
                # Sauvegarder dans le fichier
                self.save_users()
                
                # Mettre à jour l'affichage
                tree.insert('', 'end', values=(fullname, role_var.get()))
                dialog.destroy()
                
                tk.messagebox.showinfo("Succès", "Utilisateur ajouté avec succès")
            
            ttk.Button(form_frame, text="Ajouter", 
                      command=confirmer).pack(pady=10)
        
        def supprimer_utilisateur():
            selection = tree.selection()
            if not selection:
                tk.messagebox.showwarning("Attention", "Veuillez sélectionner un utilisateur")
                return
            
            username = tree.item(selection[0])['values'][0]
            if username == "ADMIN":
                tk.messagebox.showwarning("Attention", "Impossible de supprimer l'administrateur principal")
                return
                
            if tk.messagebox.askyesno("Confirmation", f"Supprimer l'utilisateur {username} ?"):
                # Supprimer l'utilisateur
                del self.users[username]
                
                # Sauvegarder dans le fichier
                self.save_users()
                
                # Mettre à jour l'affichage
                tree.delete(selection[0])
                
                tk.messagebox.showinfo("Succès", "Utilisateur supprimé avec succès")

        ttk.Button(btn_frame, text="👤 Ajouter Utilisateur", 
                  command=ajouter_utilisateur).pack(side='left', padx=5)
        ttk.Button(btn_frame, text="❌ Supprimer Utilisateur", 
                  command=supprimer_utilisateur).pack(side='left', padx=5)

    def creer_gestionnaire_articles(self, parent):
        """Crée l'interface de gestion des articles avec un design moderne"""
        # Main container with modern styling
        main_container = ttk.Frame(parent)
        main_container.pack(fill='both', expand=True, padx=20, pady=10)

        # Style configuration for modern look
        style = ttk.Style()
        style.configure('Panel.TFrame', background='#f8f9fa')
        style.configure('Header.TLabel', 
                       font=('Arial', 18, 'bold'),
                       foreground='#2c3e50',
                       padding=10)
        style.configure('Custom.Treeview',
                       background='white',
                       fieldbackground='white',
                       rowheight=40,
                       font=('Arial', 12))
        style.configure('Custom.TButton', 
                       font=('Arial', 11, 'bold'),
                       padding=10)

        # Split into two panels
        left_panel = ttk.Frame(main_container, style='Panel.TFrame')
        left_panel.pack(side='left', fill='both', expand=True, padx=(0, 10))

        right_panel = ttk.Frame(main_container, style='Panel.TFrame')
        right_panel.pack(side='left', fill='both', expand=True, padx=(10, 0))

        # Left panel - Family management
        ttk.Label(left_panel, 
                 text="GESTION DES FAMILLES",
                 style='Header.TLabel').pack(fill='x', pady=(0, 10))

        # Family management buttons with better styling
        button_frame = ttk.Frame(left_panel)
        button_frame.pack(fill='x', pady=10, padx=10)

        # Modern button style for family management
        family_button_style = {
            'font': ('Arial', 12, 'bold'),
            'relief': 'flat',
            'padx': 15,
            'pady': 10,
            'cursor': 'hand2',
            'width': 20,  # Fixed width
            'height': 2   # Fixed height
        }

        # Add family button
        tk.Button(button_frame,
                  text="➕ Nouvelle Famille",
                  bg='#28a745',  # Green
                  fg='white',
                  activebackground='#218838',
                  activeforeground='white',
                  command=self.ajouter_famille,
                  **family_button_style).pack(fill='x', pady=(0, 5))

        # Delete family button
        tk.Button(button_frame,
                  text="❌ Supprimer Famille",
                  bg='#dc3545',  # Red
                  fg='white',
                  activebackground='#c82333',
                  activeforeground='white',
                  command=self.supprimer_famille,
                  **family_button_style).pack(fill='x')

        # Separator between family list and buttons
        ttk.Separator(left_panel, orient='horizontal').pack(fill='x', pady=10, padx=10)

        # Family list frame with modern styling
        family_frame = ttk.LabelFrame(left_panel, text="Familles", padding=10)
        family_frame.pack(fill='both', expand=True)

        # Family list with icons
        self.family_list = ttk.Treeview(family_frame,
                                       show='tree',
                                       selectmode='browse',
                                       height=15,
                                       style='Custom.Treeview')
        self.family_list.pack(fill='both', expand=True, pady=(0, 10))

        # Add families with icons
        for famille in self.caisse.categories["LES FAMILLES"]:
            self.family_list.insert('', 'end', text=f"📁 {famille}")

        # Right panel - Article management
        ttk.Label(right_panel,
                 text="GESTION DES ARTICLES",
                 style='Header.TLabel').pack(fill='x', pady=(0, 10))

        # Article list
        article_frame = ttk.LabelFrame(right_panel, text="Articles", padding=10)
        article_frame.pack(fill='both', expand=True)

        # Article list with columns
        columns = ('nom', 'prix', 'photo')
        self.article_tree = ttk.Treeview(article_frame,
                                        columns=columns,
                                        show='headings',
                                        height=10,
                                        style='Custom.Treeview')

        # Configure columns
        self.article_tree.heading('nom', text='Article')
        self.article_tree.heading('prix', text='Prix')
        self.article_tree.heading('photo', text='Photo')

        self.article_tree.column('nom', width=250)
        self.article_tree.column('prix', width=100)
        self.article_tree.column('photo', width=100)

        # Add scrollbar
        scrollbar = ttk.Scrollbar(article_frame, 
                                 orient='vertical',
                                 command=self.article_tree.yview)
        self.article_tree.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side='right', fill='y')
        self.article_tree.pack(fill='both', expand=True)

        # Article management buttons
        article_btn_frame = ttk.Frame(right_panel)
        article_btn_frame.pack(fill='x', pady=10)

        # Modern button style
        button_style = {
            'font': ('Arial', 12, 'bold'),
            'relief': 'flat',
            'padx': 20,
            'pady': 10,
            'cursor': 'hand2',
            'width': 25,
            'height': 2
        }

        # Add article button
        tk.Button(article_btn_frame,
                  text="➕ Nouvel Article",
                  bg='#007bff',  # Blue
                  fg='white',
                  activebackground='#0056b3',
                  activeforeground='white',
                  command=self.ajouter_article,
                  **button_style).pack(pady=5)

        # Delete article button
        tk.Button(article_btn_frame,
                  text="❌ Supprimer Article",
                  bg='#dc3545',  # Red
                  fg='white',
                  activebackground='#c82333',
                  activeforeground='white',
                  command=self.supprimer_article,
                  **button_style).pack(pady=5)

        # Image preview frame
        preview_frame = ttk.LabelFrame(right_panel, text="Aperçu de l'Article")
        preview_frame.pack(fill='x', pady=10)

        # Create modern image preview
        self.preview_label, self.upload_button, self.info_label = self.create_image_preview(
            preview_frame,
            width=200,
            height=200,
            text="Photo Article"
        )

        # Update preview when selecting article
        def on_article_select(event):
            selection = self.article_tree.selection()
            if selection:
                item = self.article_tree.item(selection[0])
                famille = self.family_list.selection()[0]
                famille_name = self.family_list.item(famille)['text'].replace("📁 ", "")
                article_name = item['values'][0]
                
                # Get article photo path
                article = self.caisse.categories["LES FAMILLES"][famille_name]["articles"][article_name]
                if isinstance(article, dict) and "photo" in article:
                    photo_path = article["photo"]
                    if photo_path and os.path.exists(photo_path):
                        self.update_preview(self.preview_label, self.info_label, photo_path)
                    else:
                        self.preview_label.configure(image="")
                        self.info_label.configure(text="Aucune image")

        self.article_tree.bind('<<TreeviewSelect>>', on_article_select)

        # Add handler for family selection
        def on_family_select(event):
            selection = self.family_list.selection()
            if selection:
                # Clear current articles
                self.article_tree.delete(*self.article_tree.get_children())
                
                # Get selected family
                famille = self.family_list.item(selection[0])['text'].replace("📁 ", "")
                
                # Get family details
                famille_details = self.caisse.categories["LES FAMILLES"].get(famille, {})
                
                # Add articles to tree
                if isinstance(famille_details, dict) and "articles" in famille_details:
                    for article_name, article_details in famille_details["articles"].items():
                        if isinstance(article_details, dict):
                            prix = article_details.get('prix', 0)
                            photo = "Oui" if article_details.get('photo') else "Non"
                            self.article_tree.insert('', 'end', values=(article_name, f"{prix:.2f} MAD", photo))

        # Bind selection event
        self.family_list.bind('<<TreeviewSelect>>', on_family_select)

    def creer_journal_ventes(self, parent):
        """Crée l'interface du journal des ventes avec un design moderne"""
        # Main container
        main_frame = ttk.Frame(parent, padding=20)
        main_frame.pack(fill='both', expand=True)
        
        # Control panel with modern styling
        control_panel = ttk.Frame(main_frame, style='Panel.TFrame')
        control_panel.pack(fill='x', pady=(0, 20))
        
        # Date selection section
        date_frame = ttk.LabelFrame(control_panel, text="Sélection de la date", padding=10)
        date_frame.pack(side='left', padx=10, fill='y')
        
        # Date navigation with modern buttons
        nav_frame = ttk.Frame(date_frame)
        nav_frame.pack(fill='x', pady=5)
        
        button_style = {
            'font': ('Arial', 11),
            'relief': 'flat',
            'padx': 15,
            'pady': 8,
            'cursor': 'hand2'
        }
        
        # Create date variable
        self.date_var = tk.StringVar(value=datetime.now().strftime("%Y-%m-%d"))
        
        # Navigation buttons with icons
        tk.Button(nav_frame,
                 text="◀️",
                 bg='#6c757d',
                 fg='white',
                 command=self.prev_day,
                 **button_style).pack(side='left', padx=2)
        
        date_label = ttk.Label(nav_frame,
                              textvariable=self.date_var,
                              font=('Arial', 12, 'bold'),
                              width=12)
        date_label.pack(side='left', padx=10)
        
        tk.Button(nav_frame,
                 text="▶️",
                 bg='#6c757d',
                 fg='white',
                 command=self.next_day,
                 **button_style).pack(side='left', padx=2)
        
        tk.Button(nav_frame,
                 text="📅 Aujourd'hui",
                 bg='#007bff',
                 fg='white',
                 command=self.today,
                 **button_style).pack(side='left', padx=10)
        
        # User filter section (for admin only)
        if self.current_user["role"] == "admin":
            filter_frame = ttk.LabelFrame(control_panel, text="Filtres", padding=10)
            filter_frame.pack(side='left', padx=10, fill='y')
            
            ttk.Label(filter_frame,
                     text="Utilisateur:",
                     font=('Arial', 11)).pack(side='left', padx=5)
            
            self.user_var = tk.StringVar(value="Tous")
            user_combo = ttk.Combobox(filter_frame,
                                     textvariable=self.user_var,
                                     values=["Tous"] + list(self.users.keys()),
                                     state='readonly',
                                     width=20)
            user_combo.pack(side='left', padx=5)
            user_combo.bind('<<ComboboxSelected>>', lambda e: self.actualiser_journal())
        else:
            self.user_var = tk.StringVar(value=self.current_user["username"])
        
        # Print button
        print_frame = ttk.Frame(control_panel)
        print_frame.pack(side='right', padx=10)
        
        # Sales table with modern styling
        table_frame = ttk.LabelFrame(main_frame, text="Détail des ventes", padding=10)
        table_frame.pack(fill='both', expand=True)
        
        # Configure modern style for treeview
        style = ttk.Style()
        style.configure("Journal.Treeview",
                       font=('Arial', 11),
                       rowheight=30,
                       background='white',
                       fieldbackground='white')
        style.configure("Journal.Treeview.Heading",
                       font=('Arial', 11, 'bold'),
                       padding=5)
        
        # Create treeview with columns
        columns = ('heure', 'article', 'prix', 'utilisateur')
        self.sales_tree = ttk.Treeview(table_frame,
                                      columns=columns,
                                      show='headings',
                                      style="Journal.Treeview")
        
        # Configure columns
        self.sales_tree.heading('heure', text='Heure')
        self.sales_tree.heading('article', text='Article')
        self.sales_tree.heading('prix', text='Prix')
        self.sales_tree.heading('utilisateur', text='Utilisateur')
        
        self.sales_tree.column('heure', width=100)
        self.sales_tree.column('article', width=300)
        self.sales_tree.column('prix', width=150)
        self.sales_tree.column('utilisateur', width=150)
        
        # Add scrollbar
        scrollbar = ttk.Scrollbar(table_frame, orient='vertical', command=self.sales_tree.yview)
        self.sales_tree.configure(yscrollcommand=scrollbar.set)
        
        scrollbar.pack(side='right', fill='y')
        self.sales_tree.pack(fill='both', expand=True)
        
        # Summary panel
        summary_frame = ttk.LabelFrame(main_frame, text="Résumé", padding=10)
        summary_frame.pack(fill='x', pady=(20, 0))
        
        # Summary labels with modern styling
        self.total_label = ttk.Label(summary_frame,
                                    text="Total: 0.00 MAD",
                                    font=('Arial', 14, 'bold'))
        self.total_label.pack(side='left', padx=20)
        
        self.articles_label = ttk.Label(summary_frame,
                                       text="Articles: 0",
                                       font=('Arial', 14))
        self.articles_label.pack(side='left', padx=20)
        
        # Print button
        tk.Button(print_frame,
                 text="🖨️ Imprimer Journal",
                 bg='#28a745',
                 fg='white',
                 command=self.imprimer_journal,
                 **button_style).pack()
        
        # Initial update
        self.actualiser_journal()

    def prev_day(self):
        current = datetime.strptime(self.date_var.get(), "%Y-%m-%d")
        new_date = current - timedelta(days=1)
        self.date_var.set(new_date.strftime("%Y-%m-%d"))
        self.actualiser_journal()

    def next_day(self):
        current = datetime.strptime(self.date_var.get(), "%Y-%m-%d")
        new_date = current + timedelta(days=1)
        self.date_var.set(new_date.strftime("%Y-%m-%d"))
        self.actualiser_journal()

    def today(self):
        self.date_var.set(datetime.now().strftime("%Y-%m-%d"))
        self.actualiser_journal()

    def actualiser_journal(self, *args):
        """Met à jour l'affichage du journal avec totaux par famille"""
        try:
            # Clear current entries
            self.sales_tree.delete(*self.sales_tree.get_children())
            
            # Get selected date
            date = self.date_var.get()
            date_format = datetime.strptime(date, "%Y-%m-%d").strftime("%Y%m%d")
            ventes_file = self.caisse.get_sales_file_for_date(date_format)
            
            if not os.path.exists(ventes_file):
                self.total_label.configure(text="Total: 0.00 MAD")
                self.articles_label.configure(text="Articles: 0")
                return
            
            # Initialize counters
            total_jour = 0
            nb_articles = 0
            familles_stats = {}  # Dictionary to track family statistics
            
            # Read from Excel file
            wb = load_workbook(ventes_file)
            ws = wb.active
            
            for row in ws.iter_rows(min_row=2):
                if not row[0].value:
                    continue
                    
                utilisateur = row[6].value if len(row) > 6 else "Inconnu"
                article = row[2].value
                prix = float(row[3].value)
                
                # Filter by user if needed
                if self.user_var.get() != "Tous" and utilisateur != self.user_var.get():
                    continue
                
                # Find famille for this article
                famille = self.get_famille_for_article(article)
                
                # Update famille statistics
                if famille not in familles_stats:
                    familles_stats[famille] = {
                        'total': 0.0,
                        'articles': 0,
                        'items': []
                    }
                familles_stats[famille]['total'] += prix
                familles_stats[famille]['articles'] += 1
                familles_stats[famille]['items'].append((
                    row[1].value,  # Heure
                    article,
                    prix,
                    row[4].value,  # Total
                    utilisateur
                ))
                
                total_jour += prix
                nb_articles += 1
            
            # Display data grouped by famille
            for famille, stats in familles_stats.items():
                # Add famille header
                famille_id = self.sales_tree.insert('', 'end', values=(
                    '',
                    f"=== {famille} ===",
                    f"Total: {stats['total']:.2f} MAD",
                    ''
                ), tags=('famille',))
                
                # Add articles for this famille
                for item in stats['items']:
                    self.sales_tree.insert(famille_id, 'end', values=(
                        item[0],  # Heure
                        item[1],  # Article
                        f"{item[2]:.2f} MAD",  # Prix
                        item[4]  # Utilisateur
                    ))
            
            # Configure famille row style
            self.sales_tree.tag_configure('famille', 
                                        background='#f0f0f0',
                                        font=('Arial', 11, 'bold'))
            
            # Update summary
            self.total_label.configure(text=f"Total: {total_jour:.2f} MAD")
            self.articles_label.configure(text=f"Articles: {nb_articles}")
            
        except Exception as e:
            tk.messagebox.showerror("Erreur", f"Erreur de lecture: {str(e)}")

    def get_famille_for_article(self, article_name):
        """Trouve la famille d'un article"""
        for famille, data in self.caisse.categories["LES FAMILLES"].items():
            if article_name in data.get("articles", {}):
                return famille
        return "Autre"  # Default famille if not found

    def show_user_sales(self):
        """Affiche les ventes de l'utilisateur courant"""
        if not self.current_user:
            return
        
        try:
            total_ventes = 0
            total_articles = 0
            
            # Get today's date
            today = datetime.now().strftime("%Y%m%d")
            ventes_file = self.caisse.get_sales_file_for_date(today)
            
            if os.path.exists(ventes_file):
                wb = load_workbook(ventes_file)
                ws = wb.active
                
                for row in ws.iter_rows(min_row=2):
                    # Check if sale is from current user
                    if len(row) > 6 and row[6].value == self.current_user["username"]:
                        total_ventes += float(row[3].value)  # Prix
                        total_articles += 1
            
            # Show sales info in a dialog
            info_text = f"""
Ventes de {self.current_user['username']}

Total du jour: {total_ventes:.2f} MAD
Nombre d'articles: {total_articles}

Date: {datetime.now().strftime('%d/%m/%Y')}
            """
            
            tk.messagebox.showinfo("Récapitulatif des ventes", info_text)
            
        except Exception as e:
            tk.messagebox.showerror("Erreur", f"Erreur lors de la lecture des ventes: {str(e)}")

    def refresh_menu(self):
        """Rafraîchit l'affichage du menu"""
        # Clear and recreate menu section
        for widget in self.main_frame.winfo_children():
            widget.destroy()
        
        self.create_header()
        self.create_menu_section()
        self.create_order_section()
        self.create_buttons()

    def load_settings(self):
        """Charge les paramètres depuis le fichier"""
        try:
            if os.path.exists('settings.json'):
                with open('settings.json', 'r', encoding='utf-8') as f:
                    return json.load(f)
        except Exception:
            pass
        return {'cafe_name': 'CAFE ZAID', 'logo_path': ''}

    def save_settings(self, settings):
        """Sauvegarde les paramètres dans le fichier"""
        try:
            with open('settings.json', 'w', encoding='utf-8') as f:
                json.dump(settings, f, indent=4, ensure_ascii=False)
        except Exception as e:
            tk.messagebox.showerror("Erreur", f"Erreur lors de la sauvegarde: {str(e)}")

    def update_cafe_name(self, name):
        """Met à jour le nom du café dans l'interface"""
        self.root.title(f"{name} - Système de Caisse")
        for widget in self.header_frame.winfo_children():
            if isinstance(widget, ttk.Label) and widget.cget('text') == 'CAFE ZAID':
                widget.config(text=name)

    def save_article_image(self, filename, article_name):
        """Sauvegarde une image d'article et la retourne"""
        try:
            # Process and save image
            image = Image.open(filename)
            image.thumbnail((200, 200))  # Resize to max 200x200
            
            # Save with article name
            ext = os.path.splitext(filename)[1]
            new_filename = f"article_{article_name.lower()}{ext}"
            new_path = os.path.join(self.article_images_dir, new_filename)
            image.save(new_path, quality=85, optimize=True)
            
            return new_path
        except Exception as e:
            tk.messagebox.showerror("Erreur", f"Erreur de chargement de l'image: {str(e)}")

    def ajouter_famille(self):
        """Ajoute une nouvelle famille avec une interface moderne"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Nouvelle Famille")
        self.center_window(dialog, 500, 700)
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Main container
        main_frame = ttk.Frame(dialog, padding=20)
        main_frame.pack(fill='both', expand=True)
        
        # Family name section
        name_frame = ttk.LabelFrame(main_frame, text="Nom de la Famille", padding=10)
        name_frame.pack(fill='x', pady=(0, 20))
        
        name_var = tk.StringVar()
        name_entry = ttk.Entry(name_frame,
                              textvariable=name_var,
                              font=('Arial', 12),
                              width=30)
        name_entry.pack(fill='x', padx=5, pady=5)
        
        # Logo section
        logo_frame = ttk.LabelFrame(main_frame, text="Logo de la Famille", padding=10)
        logo_frame.pack(fill='both', expand=True, pady=(0, 20))
        
        # Preview area
        preview_frame = ttk.Frame(logo_frame)
        preview_frame.pack(fill='both', expand=True, pady=10)
        
        # Image preview
        preview_label = tk.Label(preview_frame,
                               width=30,
                               height=15,
                               relief='groove',
                               bg='white')
        preview_label.pack(pady=10)
        
        # Logo path
        logo_path_var = tk.StringVar()
        
        # Choose logo button
        def choose_logo():
            filename = filedialog.askopenfilename(
                title="Choisir un logo",
                filetypes=[
                    ("Images", "*.png *.jpg *.jpeg *.gif"),
                    ("Tous les fichiers", "*.*")
                ]
            )
            if filename:
                try:
                    # Process and save image
                    image = Image.open(filename)
                    image.thumbnail((300, 300))
                    
                    # Update preview
                    photo = ImageTk.PhotoImage(image)
                    preview_label.configure(image=photo)
                    preview_label.image = photo
                    
                    # Save path
                    logo_path_var.set(filename)
                except Exception as e:
                    tk.messagebox.showerror("Erreur", str(e))
        
        # Browse button
        tk.Button(logo_frame,
                  text="🖼️ Parcourir...",
                  font=('Arial', 11, 'bold'),
                  bg='#6c757d',
                  fg='white',
                  relief='flat',
                  padx=20,
                  pady=10,
                  activebackground='#5a6268',
                  activeforeground='white',
                  cursor='hand2',
                  command=choose_logo).pack(pady=10)
        
        # Action buttons
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill='x', pady=20)
        
        def save_family():
            name = name_var.get().strip().upper()
            if not name:
                tk.messagebox.showwarning("Erreur", "Veuillez entrer un nom")
                return
            
            if name in self.caisse.categories["LES FAMILLES"]:
                tk.messagebox.showwarning("Erreur", "Cette famille existe déjà")
                return
            
            # Save logo if selected
            logo_path = ""
            if logo_path_var.get():
                try:
                    # Create new filename
                    ext = os.path.splitext(logo_path_var.get())[1]
                    new_filename = f"famille_{name.lower()}{ext}"
                    new_path = os.path.join(self.famille_images_dir, new_filename)
                    
                    # Copy and resize image
                    image = Image.open(logo_path_var.get())
                    image.thumbnail((300, 300))
                    image.save(new_path, quality=90, optimize=True)
                    logo_path = new_path
                except Exception as e:
                    tk.messagebox.showerror("Erreur", f"Erreur lors de la sauvegarde du logo: {str(e)}")
                    return
            
            # Add new family
            self.caisse.categories["LES FAMILLES"][name] = {
                "articles": {},
                "photo": logo_path
            }
            
            # Save changes
            self.caisse.save_categories()
            dialog.destroy()
            
            # Refresh interface
            self.refresh_menu()
            tk.messagebox.showinfo("Succès", "Famille ajoutée avec succès")
        
        # Save button
        tk.Button(btn_frame,
                  text="💾 Enregistrer",
                  font=('Arial', 11, 'bold'),
                  bg='#28a745',
                  fg='white',
                  relief='flat',
                  padx=20,
                  pady=10,
                  activebackground='#218838',
                  activeforeground='white',
                  cursor='hand2',
                  command=save_family).pack(side='left', padx=5)
        
        # Cancel button
        tk.Button(btn_frame,
                  text="❌ Annuler",
                  font=('Arial', 11, 'bold'),
                  bg='#dc3545',
                  fg='white',
                  relief='flat',
                  padx=20,
                  pady=10,
                  activebackground='#c82333',
                  activeforeground='white',
                  cursor='hand2',
                  command=dialog.destroy).pack(side='left', padx=5)

    def supprimer_famille(self):
        """Supprime une famille sélectionnée avec gestion des images"""
        # Get selected family
        selection = self.family_list.selection()
        if not selection:
            tk.messagebox.showwarning("Erreur", "Veuillez sélectionner une famille")
            return
        
        # Get family name (remove the 📁 icon)
        famille = self.family_list.item(selection[0])['text'].replace("📁 ", "")
        
        # Confirm deletion
        if not tk.messagebox.askyesno("Confirmation", 
                                     f"Voulez-vous vraiment supprimer la famille {famille} ?\n"
                                     "Tous les articles seront également supprimés."):
            return
        
        try:
            # Get family details
            famille_details = self.caisse.categories["LES FAMILLES"].get(famille, {})
            
            # Delete family logo
            if isinstance(famille_details, dict) and "photo" in famille_details:
                logo_path = famille_details["photo"]
                if logo_path and os.path.exists(logo_path):
                    try:
                        os.remove(logo_path)
                        print(f"Logo supprimé: {logo_path}")
                    except Exception as e:
                        print(f"Erreur lors de la suppression du logo: {str(e)}")
            
            # Delete article photos
            if isinstance(famille_details, dict) and "articles" in famille_details:
                for article_name, article_details in famille_details["articles"].items():
                    if isinstance(article_details, dict) and "photo" in article_details:
                        photo_path = article_details["photo"]
                        if photo_path and os.path.exists(photo_path):
                            try:
                                os.remove(photo_path)
                                print(f"Photo d'article supprimée: {photo_path}")
                            except Exception as e:
                                print(f"Erreur lors de la suppression de la photo de {article_name}: {str(e)}")
            
            # Remove family from categories
            del self.caisse.categories["LES FAMILLES"][famille]
            
            # Save changes to categories.json
            self.caisse.save_categories()
            
            # Update display
            self.family_list.delete(selection[0])
            
            # Refresh menu interface
            self.refresh_menu()
            
            tk.messagebox.showinfo("Succès", f"Famille {famille} supprimée avec succès")
            
        except Exception as e:
            tk.messagebox.showerror("Erreur", 
                                   f"Erreur lors de la suppression de la famille {famille}: {str(e)}")

    def ajouter_article(self):
        """Ajoute un nouvel article avec une interface moderne"""
        # Get selected family first
        selection = self.family_list.selection()
        if not selection:
            tk.messagebox.showwarning("Erreur", "Veuillez d'abord sélectionner une famille")
            return
        
        famille = self.family_list.item(selection[0])['text'].replace("📁 ", "")
        
        # Create dialog window
        dialog = tk.Toplevel(self.root)
        dialog.title("Nouvel Article")
        self.center_window(dialog, 500, 800)
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Main container with padding
        main_frame = ttk.Frame(dialog, padding=20)
        main_frame.pack(fill='both', expand=True)
        
        # Title section
        ttk.Label(main_frame,
                 text=f"NOUVEL ARTICLE - {famille}",
                 font=('Arial', 16, 'bold'),
                 foreground='#2c3e50').pack(pady=(0, 20))
        
        # Form section
        form_frame = ttk.LabelFrame(main_frame, text="Détails", padding=15)
        form_frame.pack(fill='x', pady=(0, 20))
        
        # Name field
        name_frame = ttk.Frame(form_frame)
        name_frame.pack(fill='x', pady=10)
        ttk.Label(name_frame, 
                 text="Nom:",
                 font=('Arial', 12)).pack(side='left')
        name_var = tk.StringVar()
        ttk.Entry(name_frame,
                 textvariable=name_var,
                 font=('Arial', 12),
                 width=30).pack(side='left', padx=10)
        
        # Price field
        price_frame = ttk.Frame(form_frame)
        price_frame.pack(fill='x', pady=10)
        ttk.Label(price_frame,
                 text="Prix:",
                 font=('Arial', 12)).pack(side='left')
        price_var = tk.StringVar()
        ttk.Entry(price_frame,
                 textvariable=price_var,
                 font=('Arial', 12),
                 width=10).pack(side='left', padx=10)
        ttk.Label(price_frame,
                 text="MAD",
                 font=('Arial', 12)).pack(side='left')
        
        # Photo section
        photo_frame = ttk.LabelFrame(main_frame, text="Photo de l'Article", padding=15)
        photo_frame.pack(fill='both', expand=True, pady=(0, 20))
        
        # Preview area
        preview_label = tk.Label(photo_frame,
                               width=30,
                               height=15,
                               relief='groove',
                               bg='white')
        preview_label.pack(pady=10)
        
        # Image info
        info_label = ttk.Label(photo_frame,
                              text="Aucune image",
                              font=('Arial', 10),
                              foreground='#6c757d')
        info_label.pack(pady=5)
        
        # Image path variable
        photo_path_var = tk.StringVar()
        
        def choose_photo():
            filename = filedialog.askopenfilename(
                title="Choisir une photo",
                filetypes=[
                    ("Images", "*.png *.jpg *.jpeg *.gif"),
                    ("Tous les fichiers", "*.*")
                ]
            )
            if filename:
                try:
                    # Process and save image
                    image = Image.open(filename)
                    image.thumbnail((300, 300))
                    
                    # Update preview
                    photo = ImageTk.PhotoImage(image)
                    preview_label.configure(image=photo)
                    preview_label.image = photo
                    
                    # Save path
                    photo_path_var.set(filename)
                    
                    # Update info
                    size = os.path.getsize(filename) / 1024  # KB
                    info_label.configure(text=f"{image.size[0]}x{image.size[1]} px • {size:.1f} KB")
                    
                except Exception as e:
                    tk.messagebox.showerror("Erreur", str(e))
        
        # Browse button
        tk.Button(photo_frame,
                  text="🖼️ Parcourir...",
                  font=('Arial', 12, 'bold'),
                  bg='#6c757d',
                  fg='white',
                  relief='flat',
                  padx=20,
                  pady=10,
                  activebackground='#5a6268',
                  activeforeground='white',
                  cursor='hand2',
                  command=choose_photo).pack(pady=10)
        
        # Action buttons
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill='x', pady=20)
        
        # Button style
        button_style = {
            'font': ('Arial', 12, 'bold'),
            'relief': 'flat',
            'padx': 25,
            'pady': 12,
            'cursor': 'hand2'
        }
        
        # Center buttons
        btn_container = ttk.Frame(btn_frame)
        btn_container.pack(anchor='center')
        
        # Save button
        tk.Button(btn_container,
                  text="💾 Enregistrer",
                  bg='#28a745',
                  fg='white',
                  activebackground='#218838',
                  activeforeground='white',
                  command=lambda: save_article(famille),
                  **button_style).pack(side='left', padx=10)
        
        # Cancel button
        tk.Button(btn_container,
                  text="❌ Annuler",
                  bg='#dc3545',
                  fg='white',
                  activebackground='#c82333',
                  activeforeground='white',
                  command=dialog.destroy,
                  **button_style).pack(side='left', padx=10)
        
        def save_article(famille):
            name = name_var.get().strip().upper()
            try:
                price = float(price_var.get().strip())
            except ValueError:
                tk.messagebox.showwarning("Erreur", "Prix invalide")
                return
            
            if not name:
                tk.messagebox.showwarning("Erreur", "Veuillez entrer un nom")
                return
            
            if name in self.caisse.categories["LES FAMILLES"][famille].get("articles", {}):
                tk.messagebox.showwarning("Erreur", "Cet article existe déjà")
                return
            
            # Save photo if selected
            photo_path = ""
            if photo_path_var.get():
                try:
                    # Create new filename
                    ext = os.path.splitext(photo_path_var.get())[1]
                    new_filename = f"article_{name.lower()}{ext}"
                    new_path = os.path.join(self.article_images_dir, new_filename)
                    
                    # Copy and resize image
                    image = Image.open(photo_path_var.get())
                    image.thumbnail((300, 300))
                    image.save(new_path, quality=90, optimize=True)
                    photo_path = new_path
                except Exception as e:
                    tk.messagebox.showerror("Erreur", f"Erreur lors de la sauvegarde de la photo: {str(e)}")
                    return
            
            # Add new article
            if "articles" not in self.caisse.categories["LES FAMILLES"][famille]:
                self.caisse.categories["LES FAMILLES"][famille]["articles"] = {}
                
            self.caisse.categories["LES FAMILLES"][famille]["articles"][name] = {
                "prix": price,
                "photo": photo_path
            }
            
            # Save changes
            self.caisse.save_categories()
            dialog.destroy()
            
            # Refresh interface
            self.refresh_menu()
            tk.messagebox.showinfo("Succès", "Article ajouté avec succès")

    def center_window(self, window, width=None, height=None):
        """Centre une fenêtre sur l'écran"""
        # Get screen dimensions
        screen_width = window.winfo_screenwidth()
        screen_height = window.winfo_screenheight()
        
        # Use provided dimensions or window's current size
        if width is None:
            width = window.winfo_width()
        if height is None:
            height = window.winfo_height()
        
        # Calculate position
        x = (screen_width - width) // 2
        y = (screen_height - height) // 2
        
        # Set window geometry
        window.geometry(f"{width}x{height}+{x}+{y}")

    def choose_backup_location(self, location_var):
        """Ouvre un dialogue pour choisir le dossier de sauvegarde"""
        folder = filedialog.askdirectory(
            title="Choisir le dossier de sauvegarde",
            initialdir=location_var.get()
        )
        if folder:
            location_var.set(folder)

    def save_all_settings(self, name, logo_path, auto_backup, interval, location):
        """Sauvegarde tous les paramètres"""
        try:
            settings = {
                'cafe_name': name,
                'logo_path': logo_path,
                'auto_backup': auto_backup,
                'backup_interval': int(interval),
                'backup_location': location
            }
            
            # Create backup directory if it doesn't exist
            if not os.path.exists(location):
                os.makedirs(location)
            
            # Save settings
            with open("settings.json", "w") as f:
                json.dump(settings, f, indent=4)
            
            # Update interface
            self.update_cafe_name(name)
            self.create_header()
            
            tk.messagebox.showinfo("Succès", "Paramètres sauvegardés avec succès")
            
        except Exception as e:
            tk.messagebox.showerror("Erreur", f"Erreur lors de la sauvegarde: {str(e)}")

    def manual_backup(self):
        """Effectue une sauvegarde manuelle des données"""
        try:
            # Create backup directory with timestamp
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            backup_dir = os.path.join("backups", f"backup_{timestamp}")
            os.makedirs(backup_dir, exist_ok=True)
            
            # Files to backup
            files_to_backup = [
                "categories.json",
                "users.json",
                "settings.json"
            ]
            
            # Copy each file
            for file in files_to_backup:
                if os.path.exists(file):
                    shutil.copy2(file, backup_dir)
                    print(f"Fichier sauvegardé: {file}")
            
            # Backup images directory if it exists
            if os.path.exists(self.images_dir):
                shutil.copytree(
                    self.images_dir,
                    os.path.join(backup_dir, "images"),
                    dirs_exist_ok=True
                )
                print("Images sauvegardées")
            
            # Backup journal files
            journal_dir = "journal_backup"
            if os.path.exists(journal_dir):
                shutil.copytree(
                    journal_dir,
                    os.path.join(backup_dir, "journal_backup"),
                    dirs_exist_ok=True
                )
                print("Journal sauvegardé")
            
            tk.messagebox.showinfo(
                "Succès",
                f"Sauvegarde effectuée avec succès dans:\n{backup_dir}"
            )
            
        except Exception as e:
            tk.messagebox.showerror(
                "Erreur",
                f"Erreur lors de la sauvegarde: {str(e)}"
            )

    def imprimer_journal(self):
        """Imprime le journal des ventes"""
        try:
            # Create filename with date
            date = self.date_var.get()
            filename = f"journal_ventes_{date.replace('-', '')}.txt"
            
            # Get filtered data
            data = []
            total = 0
            
            # Process each famille group
            for famille_item in self.sales_tree.get_children():
                famille_values = self.sales_tree.item(famille_item)['values']
                
                # Add famille header
                data.append(famille_values)
                
                # Get famille total from the prix column (format: "Total: XX.XX MAD")
                if famille_values[2].startswith("Total:"):
                    famille_total = float(famille_values[2].replace("Total:", "").replace("MAD", "").strip())
                    total += famille_total
                
                # Add articles in this famille
                for article_item in self.sales_tree.get_children(famille_item):
                    article_values = self.sales_tree.item(article_item)['values']
                    data.append(article_values)
            
            # Write to file
            with open(filename, 'w', encoding='utf-8') as f:
                f.write(f"Journal des Ventes - {date}\n")
                f.write("=" * 80 + "\n\n")
                
                # Write data with proper formatting
                for row in data:
                    if row[1].startswith("==="):  # Famille header
                        f.write("\n" + "=" * 80 + "\n")
                        f.write(f"{row[1]}\n")
                        f.write(f"{row[2]}  {row[3]}\n")
                        f.write("-" * 80 + "\n")
                    else:  # Article row
                        f.write(f"{row[0]:<10} {row[1]:<30} {row[2]:<15} {row[3]:<15} {row[4]:<15}\n")
                
                # Write grand total
                f.write("\n" + "=" * 80 + "\n")
                f.write(f"TOTAL GÉNÉRAL: {total:.2f} MAD\n")
                f.write("=" * 80 + "\n")
            
            # Open file with default application
            if os.name == 'nt':  # Windows
                os.startfile(filename)
            else:  # macOS and Linux
                os.system(f'open {filename}')
            
            tk.messagebox.showinfo("Succès", "Journal exporté avec succès")
            
        except Exception as e:
            tk.messagebox.showerror("Erreur", f"Erreur lors de l'impression: {str(e)}")

    def effacer_commande(self):
        """Efface la commande en cours sans confirmation"""
        self.caisse.nouvelle_commande()
        self.update_order_display()

    def save_famille(self, name, photo_path):
        """Sauvegarde une nouvelle famille et retourne au menu"""
        try:
            # Existing save logic...
            
            # Save changes
            self.caisse.save_categories()
            
            # Refresh interface and return to menu
            self.refresh_menu()
            if hasattr(self, 'admin_window') and self.admin_window:
                self.admin_window.destroy()
            
            # Show success message
            tk.messagebox.showinfo("Succès", "Famille ajoutée avec succès")
            
        except Exception as e:
            tk.messagebox.showerror("Erreur", f"Erreur lors de la sauvegarde: {str(e)}")

    def save_article(self, famille, name, price, photo_path):
        """Sauvegarde un nouvel article et retourne au menu"""
        try:
            # Existing save logic...
            
            # Save changes
            self.caisse.save_categories()
            
            # Refresh interface and return to menu
            self.refresh_menu()
            if hasattr(self, 'admin_window') and self.admin_window:
                self.admin_window.destroy()
            
            # Show success message
            tk.messagebox.showinfo("Succès", "Article ajouté avec succès")
            
        except Exception as e:
            tk.messagebox.showerror("Erreur", f"Erreur lors de la sauvegarde: {str(e)}")

if __name__ == "__main__":
    root = tk.Tk()
    app = CaisseGUI(root)
    root.mainloop() 