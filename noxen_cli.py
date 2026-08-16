import argparse
import os
import pandas as pd
from openpyxl import load_workbook, Workbook

def initialiser_dashboard(chemin_dashboard):
    if not os.path.exists(chemin_dashboard):
        wb = Workbook()
        ws_leads = wb.active
        ws_leads.title = "Leads à appeler"
        ws_leads.append(["Nom du Client", "Contact", "Offre Choisie", "Statut"])
        
        ws_clients = wb.create_sheet("Clients Actifs")
        ws_clients.append([
            "Nom du Client", 
            "Offre", 
            "Rendez-vous", 
            "Frontend", 
            "Backend", 
            "Statut Paiement", 
            "Prochain RDV"
        ])
        wb.save(chemin_dashboard)

def inserer_leads(fichier_leads, fichier_dashboard):
    initialiser_dashboard(fichier_dashboard)
    
    if not os.path.exists(fichier_leads):
        print(f"[ERREUR] Le fichier de leads '{fichier_leads}' est introuvable.")
        return

    if fichier_leads.endswith('.csv'):
        df_leads = pd.read_csv(fichier_leads)
    else:
        df_leads = pd.read_excel(fichier_leads)

    # Mappage de vos colonnes réelles vers les en-têtes du Dashboard
    mapping = {
        'Nom société/cabinet': 'Nom du Client',
        'Téléphone': 'Contact',
        'Nom du Client': 'Nom du Client',
        'Contact': 'Contact'
    }
    df_leads = df_leads.rename(columns=mapping)

    if 'Nom du Client' not in df_leads.columns:
        df_leads['Nom du Client'] = "Inconnu"
    if 'Contact' not in df_leads.columns:
        df_leads['Contact'] = "Contact manquant"

    # Gestion des valeurs manquantes (absence d'infos)
    df_leads['Nom du Client'] = df_leads['Nom du Client'].fillna("Inconnu")
    df_leads['Contact'] = df_leads['Contact'].fillna("Contact manquant")
    df_leads['Offre Choisie'] = "Pack Pro"
    df_leads['Statut'] = "En attente"

    book = load_workbook(fichier_dashboard)
    ws_leads = book["Leads à appeler"]
    ws_clients = book["Clients Actifs"]

    noms_existants = set()
    contacts_existants = set()
    
    for row in range(2, ws_leads.max_row + 1):
        n = ws_leads.cell(row=row, column=1).value
        c = ws_leads.cell(row=row, column=2).value
        if n: noms_existants.add(str(n).strip().lower())
        if c: contacts_existants.add(str(c).strip().lower())

    for row in range(2, ws_clients.max_row + 1):
        n = ws_clients.cell(row=row, column=1).value
        if n: noms_existants.add(str(n).strip().lower())

    ajoutes_count = 0
    doublons_count = 0

    for _, row in df_leads.iterrows():
        nom = str(row['Nom du Client']).strip()
        contact = str(row['Contact']).strip()
        offre = str(row.get('Offre Choisie', 'Pack Pro')).strip()
        statut = str(row.get('Statut', 'En attente')).strip()

        # Anti-doublon strict
        if nom.lower() in noms_existants or (contact != "Contact manquant" and contact.lower() in contacts_existants):
            doublons_count += 1
            continue

        ws_leads.append([nom, contact, offre, statut])
        noms_existants.add(nom.lower())
        if contact != "Contact manquant":
            contacts_existants.add(contact.lower())
        
        ajoutes_count += 1

    book.save(fichier_dashboard)
    print(f"\n[SUCCÈS] Insertion dans '{fichier_dashboard}' :")
    print(f" - Nouveaux leads ajoutés : {ajoutes_count}")
    print(f" - Doublons ignorés : {doublons_count}")

def synchroniser_clients(fichier_dashboard):
    if not os.path.exists(fichier_dashboard):
        print(f"[ERREUR] Le dashboard '{fichier_dashboard}' n'existe pas.")
        return

    book = load_workbook(fichier_dashboard)
    if "Leads à appeler" not in book.sheetnames or "Clients Actifs" not in book.sheetnames:
        print("[ERREUR] Les onglets requis sont introuvables dans le fichier.")
        return

    ws_leads = book["Leads à appeler"]
    ws_clients = book["Clients Actifs"]

    transferts_count = 0

    for row_idx in range(2, ws_leads.max_row + 1):
        statut_cell = ws_leads.cell(row=row_idx, column=4).value
        nom_lead = ws_leads.cell(row=row_idx, column=1).value
        offre_lead = ws_leads.cell(row=row_idx, column=3).value

        if statut_cell and str(statut_cell).strip().lower() == "validé" and nom_lead:
            deja_dans_clients = False
            for c_row in range(2, ws_clients.max_row + 1):
                if str(ws_clients.cell(row=c_row, column=1).value).strip().lower() == str(nom_lead).strip().lower():
                    deja_dans_clients = True
                    break
            
            if not deja_dans_clients:
                ws_clients.append([
                    nom_lead,
                    offre_lead,
                    "Planifié",
                    "En cours",
                    "En attente",
                    "En attente",
                    "À définir"
                ])
                transferts_count += 1

    book.save(fichier_dashboard)
    print(f"\n[SUCCÈS] Synchronisation réussie :")
    print(f" - {transferts_count} lead(s) 'Validé(s)' transféré(s) vers l'onglet 'Clients Actifs'.")

def main():
    parser = argparse.ArgumentParser(description="CLI de gestion des leads et clients pour Noxen.")
    subparsers = parser.add_subparsers(dest="command", help="Commandes disponibles")

    # Commande 1 : insert
    parser_insert = subparsers.add_parser("insert", help="Insérer de nouveaux leads depuis un fichier")
    parser_insert.add_argument("leads_file", help="Fichier de leads source (CSV ou Excel)")
    parser_insert.add_argument("to", help="Mot clé de liaison (doit être 'to')")
    parser_insert.add_argument("dashboard_file", help="Fichier Excel du dashboard")

    # Commande 2 : sync
    parser_sync = subparsers.add_parser("sync", help="Transférer les leads validés du dashboard vers l'onglet clients")
    parser_sync.add_argument("dashboard_file", help="Fichier Excel du dashboard")

    args = parser.parse_args()

    if args.command == "insert":
        if args.to.lower() == "to":
            inserer_leads(args.leads_file, args.dashboard_file)
        else:
            print("[ERREUR] Syntaxe invalide. Utilisez : python noxen_cli.py insert <leads> to <dashboard.xlsx>")
    elif args.command == "sync":
        synchroniser_clients(args.dashboard_file)
    else:
        parser.print_help()

if __name__ == "__main__":
    main()