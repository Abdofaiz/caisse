from openpyxl import Workbook, load_workbook
from datetime import datetime
import os
import json
import shutil

class Caisse:
    def __init__(self):
        self.categories = self.load_categories()
        self.stock = {
            "Café": 100,
            "Thé": 100,
            "Croissant": 50,
            "Pain au chocolat": 50
        }
        self.commande_courante = []
        self.ventes_dir = "ventes"
        self.ensure_ventes_directory()
        self.fichier_excel = self.get_current_sales_file()

    def load_categories(self):
        """Charge les catégories depuis le fichier JSON"""
        if os.path.exists("categories.json"):
            try:
                with open("categories.json", "r", encoding='utf-8') as file:
                    return json.load(file)
            except Exception:
                return self._default_categories()
        return self._default_categories()

    def save_categories(self):
        """Sauvegarde les catégories dans le fichier JSON"""
        try:
            with open("categories.json", "w", encoding='utf-8') as file:
                json.dump(self.categories, file, indent=4, ensure_ascii=False)
            return True
        except Exception as e:
            print(f"Erreur lors de la sauvegarde des catégories: {str(e)}")
            return False

    def _default_categories(self):
        """Retourne les catégories par défaut"""
        return {
            "LES FAMILLES": {
                "BOISSONS": {
                    "EAU": 2.00,
                    "COCA": 3.50,
                    "SODA": 3.50,
                    "EAU 1.5L": 3.50
                },
                "PLATS": {
                    "SANDWICH": 8.00,
                    "PANINI": 8.50,
                    "TACOS": 9.00
                },
                "DESSERTS": {
                    "GATEAU": 4.00,
                    "GLACE": 3.50,
                    "FRUIT": 2.50
                }
            },
            "LES ARTICLES": {
                "SODA 0.5L": 3.50,
                "EAU 0.5L": 2.00,
                "EAU 1.5L": 3.50,
                "LIMON": 4.00,
                "ORANGE": 4.00,
                "ORANGE CAROTTE": 5.00,
                "LIMON BANANE": 5.00,
                "PANACHÉ": 4.50,
                "ZAZAA": 5.50,
                "AVOCADO": 6.00,
                "MANGUE": 6.00,
                "MOJITO": 6.50
            }
        }

    def ensure_ventes_directory(self):
        """Assure que le répertoire des ventes existe"""
        if not os.path.exists(self.ventes_dir):
            os.makedirs(self.ventes_dir)
        
    def get_current_sales_file(self):
        """Retourne le fichier de ventes du jour"""
        date = datetime.now().strftime("%Y%m%d")
        return os.path.join(self.ventes_dir, f"ventes_{date}.xlsx")

    def _initialiser_excel(self):
        """Initialise le fichier Excel des ventes si nécessaire"""
        if not os.path.exists(self.fichier_excel):
            wb = Workbook()
            ws = wb.active
            ws.title = "Ventes"
            # Add utilisateur to headers
            ws.append(["Date", "Heure", "Article", "Prix", "Total", "Mode Paiement", "Utilisateur"])
            wb.save(self.fichier_excel)

    def get_sales_file_for_date(self, date_str):
        """Retourne le fichier de ventes pour une date donnée"""
        return os.path.join(self.ventes_dir, f"ventes_{date_str}.xlsx")

    def afficher_menu(self):
        """Affiche le menu avec les catégories"""
        print("\n=== MENU ===")
        for categorie, articles in self.categories.items():
            print(f"\n{categorie}")
            print("-" * 40)
            for article, prix in articles.items():
                print(f"{article:<25} {prix:>6.2f}€")

    def ajouter_article(self, famille, nom, prix, photo_path=None):
        """Ajoute un nouvel article avec photo"""
        if famille in self.categories["LES FAMILLES"]:
            self.categories["LES FAMILLES"][famille]["articles"][nom] = {
                "prix": float(prix),
                "photo": photo_path
            }
            self.save_categories()
            return True
        return False

    def supprimer_article(self, famille, nom):
        """Supprime un article"""
        if famille in self.categories["LES FAMILLES"]:
            if nom in self.categories["LES FAMILLES"][famille]:
                del self.categories["LES FAMILLES"][famille][nom]
                self.save_categories()
                return True
        return False

    def ajouter_famille(self, nom, photo=""):
        """Ajoute une nouvelle famille avec photo optionnelle"""
        if nom not in self.categories["LES FAMILLES"]:
            self.categories["LES FAMILLES"][nom] = {
                "articles": {},
                "photo": photo
            }
            self.save_categories()
            return True
        return False

    def supprimer_famille(self, nom):
        """Supprime une famille"""
        if nom in self.categories["LES FAMILLES"]:
            del self.categories["LES FAMILLES"][nom]
            self.save_categories()
            return True
        return False

    def calculer_total(self):
        """Calcule le total de la commande"""
        return round(sum(item['prix'] for item in self.commande_courante), 2)

    def enregistrer_vente(self, mode_paiement="ESPÈCES", utilisateur=""):
        """Enregistre la vente avec l'utilisateur"""
        if not self.commande_courante:
            return False

        # Mettre à jour le fichier de ventes actuel
        self.fichier_excel = self.get_current_sales_file()
        self._initialiser_excel()

        try:
            # Créer une copie de sauvegarde avant modification
            backup_file = f"{self.fichier_excel}.backup"
            shutil.copy2(self.fichier_excel, backup_file)

            # Ouvrir le fichier Excel
            wb = load_workbook(self.fichier_excel)
            ws = wb.active
            maintenant = datetime.now()
            
            # Préparer les données à écrire
            nouvelles_lignes = []
            for item in self.commande_courante:
                nouvelles_lignes.append([
                    maintenant.strftime("%Y-%m-%d"),
                    maintenant.strftime("%H:%M:%S"),
                    item['article'],
                    item['prix'],
                    self.calculer_total(),
                    mode_paiement,
                    utilisateur
                ])
            
            # Écrire les données
            for ligne in nouvelles_lignes:
                ws.append(ligne)
            
            # Sauvegarder dans un fichier temporaire
            temp_file = f"{self.fichier_excel}.temp"
            wb.save(temp_file)
            wb.close()
            
            # Remplacer le fichier original
            if os.path.exists(self.fichier_excel):
                os.remove(self.fichier_excel)
            os.rename(temp_file, self.fichier_excel)
            
            # Supprimer la sauvegarde
            if os.path.exists(backup_file):
                os.remove(backup_file)
            
            # Sauvegarder dans le journal de secours
            self._sauvegarder_journal_secours(nouvelles_lignes)
            
            return True
            
        except Exception as e:
            print(f"Erreur lors de l'enregistrement de la vente: {str(e)}")
            if os.path.exists(backup_file):
                os.remove(self.fichier_excel)
                os.rename(backup_file, self.fichier_excel)
            return False

    def _sauvegarder_journal_secours(self, lignes):
        """Sauvegarde une copie du journal au format texte"""
        try:
            journal_dir = "journal_backup"
            if not os.path.exists(journal_dir):
                os.makedirs(journal_dir)
            
            date_fichier = datetime.now().strftime("%Y%m%d")
            backup_file = os.path.join(journal_dir, f"journal_{date_fichier}.txt")
            
            # Ajouter les nouvelles lignes au fichier de sauvegarde
            with open(backup_file, 'a', encoding='utf-8') as f:
                for ligne in lignes:
                    f.write(f"{','.join(map(str, ligne))}\n")
                
        except Exception as e:
            print(f"Erreur lors de la sauvegarde du journal de secours: {str(e)}")

    def nouvelle_commande(self):
        self.commande_courante = []

    def obtenir_statistiques(self):
        """Calcule les statistiques des ventes"""
        wb = load_workbook(self.fichier_excel)
        ws = wb.active
        
        ventes_par_article = {}
        total_ventes = 0
        
        # Ignorer la première ligne (en-têtes)
        for row in ws.iter_rows(min_row=2):
            article = row[2].value  # Colonne Article
            prix = float(row[3].value)  # Colonne Prix
            
            if article in ventes_par_article:
                ventes_par_article[article]['quantite'] += 1
                ventes_par_article[article]['total'] += prix
            else:
                ventes_par_article[article] = {
                    'quantite': 1,
                    'total': prix
                }
            total_ventes += prix

        print("\n=== Statistiques des ventes ===")
        print(f"Total des ventes: {round(total_ventes, 2)}€")
        print("\nDétail par article:")
        for article, stats in ventes_par_article.items():
            print(f"{article}: {stats['quantite']} vendus - {round(stats['total'], 2)}€")

    def modifier_prix(self, article, nouveau_prix):
        """Modifier le prix d'un article"""
        for categorie in self.categories.values():
            if article in categorie:
                categorie[article] = round(float(nouveau_prix), 2)
                print(f"Prix de {article} modifié à {nouveau_prix}€")
                return
        print("Article non trouvé dans le menu")

    def ajouter_stock(self, article, quantite):
        """Ajouter du stock pour un article"""
        if article in self.stock:
            self.stock[article] += int(quantite)
            print(f"Stock de {article} mis à jour: {self.stock[article]} unités")
        else:
            print("Article non trouvé dans le stock")

    def verifier_stock(self):
        """Affiche l'état du stock"""
        print("\n=== ÉTAT DU STOCK ===")
        for article, quantite in self.stock.items():
            print(f"{article}: {quantite} unités")
            if quantite < 10:
                print(f"⚠️ Stock faible pour {article} !")

# Exemple d'utilisation
if __name__ == "__main__":
    caisse = Caisse()
    
    # Afficher le menu
    caisse.afficher_menu()
    
    # Vérifier le stock
    caisse.verifier_stock()
    
    # Exemple de commande
    caisse.ajouter_article("MOJITO", "MOJITO", 6.50)
    caisse.ajouter_article("SANDWICH", "SANDWICH", 8.00)
    print(f"Total à payer : {caisse.calculer_total()}€")
    
    # Enregistrer la vente dans Excel
    caisse.enregistrer_vente()
    
    # Exemple de modification de prix
    caisse.modifier_prix("Café", 2.80)
    
    # Exemple d'ajout de stock
    caisse.ajouter_stock("Croissant", 20)
    
    # Afficher les statistiques
    caisse.obtenir_statistiques() 