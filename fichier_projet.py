
import csv
import os
import json
import openpyxl
from datetime import datetime
##################################################################
###### Auteurs:
# BIAYE Bernadette
# DIAGNE Ndeye Fatou
# GBAYE Boukola
# OTCHOFFA Karline
##################################################################

###################  ATTENTION ###################################
# NE CHANGEZ PAS LES CODES DONNÉS de certaines fonctions
# RESPECTEZ LES SIGNATURES des fonctions

#################################################################
############## Lecture d'un fichier CSV  ###########
#################################################################

# Fonction écrite 
def lecture_fichier(nom_fichier):
    """
    Permet de lire un fichier de façon dynamique.
    
    Args : 
        nom_fichier (type csv) : nom du fichier à lire. 
    
    Return :
        list : liste de dictionnaires qui representent les lignes du jeu de donnée. 
    """
    # Récupération du nom du répertoire avec la fonction "os.path.dirname"
    repertoire_script = os.path.dirname(nom_fichier) 
    
    # Récupération du chemin d'accès en joignant le repertoire au nom du fichier
    chemin_fichier = os.path.join(repertoire_script,nom_fichier)
    
    with open(chemin_fichier,"r",encoding = "UTF-8") as fich:
        # recuperer le fichier sous forme d'une liste de dictionnaire 
        donnees = list(csv.DictReader(fich))
        
        return donnees

#################################################################
############## Fonctions de Nettoyage du jeu de données  ########
#################################################################
#CODE FONCTION COMPLET À NE PAS MODIFIER
def recuperer_colonne (donnees, nom_colonne):
    """
    Récupère toutes les valeurs d'une colonne spécifiée à partir d'un jeu de données.

    Args:
        donnees (list): Une liste de dictionnaires
        nom_colonne (str): dont on souhaite extraire les valeurs.

    Returns:
        list: Une liste contenant les valeurs de la colonne spécifiée pour chaque
        enregistrement du jeu de données.
    """
    colonne = []
    for el in donnees:
        colonne.append(el[nom_colonne])
    return colonne
    #ou avec une liste de compréhension return [el.get(nom_colonne) for el in donnees]

# Fonction écrite 
def compter_nbre_val_manquantes(colonne):
    """
    Compte le nombre de valeurs manquantes dans une colonne donnée.
    
    Args :
        colonne (list) : une liste des éléments de la colonne.
    
    Returns :
        nombre : la somme des valeurs manquantes dans la colonne indiquée.
    """
    cpt =0
    valeur = "NA"
    for car in colonne:
        # Vérifier si la colonne comporte des valeurs manquantes.
        
        if car == valeur or car == "": 
            cpt += 1
    return cpt  
    # ou colonne.count("NA","")

# Fonction écrite 
def total_val_manquantes_par_col (donnees):

    """
    Calcule le nombre de valeurs manquantes pour chaque colonne dans un jeu de données.
    Elle renvoie un dictionnaire où les clés sont les noms des colonnes et les valeurs 
    sont le total de valeurs manquantes dans chaque colonne.

    Args:
        donnees (list): Liste de dictionnaires 

    Returns:
        dict: Un dictionnaire où chaque clé est un nom de colonne et chaque valeur 
        est le total de valeurs manquantes dans cette colonne.
    """
    # Création d'une variable de type dict qui va contenir les noms des colonnes en clé
    # et en valeur le nombre de valeurs manquantes
    dictionnaire={}
    liste=list(donnees[0].keys())
    for nom_colonne in liste:
        colonne = recuperer_colonne(donnees, nom_colonne)
        valeur = compter_nbre_val_manquantes(colonne)
        dictionnaire[nom_colonne] = valeur
    return dictionnaire

# Fonction complétée 
def remplacer_val_manquantes(donnees, nom_colonne):
    """
    Remplace les valeurs manquantes dans une colonne spécifiée par des valeurs par 
    défaut selon le type de données.

    Args:
        donnees (list): Une liste de dictionnaires 
        nom_colonne (str): dans laquelle on remplace les valeurs manquantes.

    Returns:
        None
    """
    # Définir la valeur d'imputation en fonction du nom de la colonne
    if nom_colonne in ["motivation", "birth_date", "birth_country_current",
                      "ISO", "birth_country"]:
        nv_val = "Inconnue"
    elif nom_colonne in ["organization_name", "organization_city", "organization_country"
                         , "sex"]:
        nv_val = "N/A" # Non applicable pour les organisations et le sexe
    else:
        # Par défaut, on utilise None pour les colonnes où une valeur
        #spécifique n'est pas définie
        nv_val = None
    # Parcours des lignes du jeu pour voir s'il y a des valeurs manquantes 
    # et on les remplace par le nv_val correspondant
    for ligne in  donnees:
        if ligne[nom_colonne] == 'NA' or ligne[nom_colonne] == "":
            ligne[nom_colonne]=nv_val


#CODE FONCTION COMPLET À NE PAS MODIFIER
def convertir_col_en_numerique(donnees, nom_colonne):
    """
    Convertit une colonne de données en type numérique si applicable.

    Args:
        donnees (list): Une liste de dictionnaires
        nom_colonne (str): à convertir en type numérique.

    Returns:
        None
    """
    if nom_colonne == "birth_date":
        for record in donnees:
            if record[nom_colonne] != "Inconnue":
                # Convertir la chaîne en objet date
                record[nom_colonne] = datetime.strptime(record[nom_colonne], '%Y-%m-%d').date()

    elif nom_colonne == "year":
        #Pas de valeur manquantes donc on convertit sans passer par des tests
        for record in donnees:
            record[nom_colonne] = int(record[nom_colonne])

# Fonction écrite 
def creer_jeu_donnees_valide(donnees):
    """
    Modifie le jeu de données en un jeu valide en remplaçant les valeurs manquantes par des valeurs
    par défaut et en convertissant les colonnes numériques en types numériques.

    Args:
        donnees (list): Une liste de dictionnaires

    Returns:
        None: La fonction modifie directement la liste de dictionnaires en la rendant
        valide
    """
    for nom_colonne in donnees[0].keys():
        remplacer_val_manquantes(donnees, nom_colonne)
        convertir_col_en_numerique(donnees, nom_colonne)

#################################################################
############## Fonctions pour ajouter des colonnes  ########
#################################################################
#CODE FONCTION COMPLET À NE PAS MODIFIER
def ajouter_col_age_au_prix(donnees):
    """
    Ajoute une colonne "age_au_prix" au jeu de données, indiquant l'âge du lauréat
    au moment de l'obtention du prix Nobel. Si la date de naissance est inconnue, 
    la valeur de "age_au_prix" est fixée à None.

    Args:
        donnees (list): Liste de dictionnaires

    Returns:
        None: La fonction modifie directement la liste de dictionnaires en ajoutant
              une nouvelle clé "age_au_prix" pour chaque lauréat.
    """
    for laureat in donnees:
        # Vérifie si la date de naissance est renseignée
        if laureat["birth_date"] != "Inconnue":
            age = laureat["year"] - laureat["birth_date"].year
            laureat['age_au_prix'] = age
        else:
            # Si la date de naissance est inconnue, on met 'age_au_prix' à None
            laureat['age_au_prix'] = None

# Fonction écrite 
def ajouter_col_pct_part_prix(donnees):
    """
    Ajoute une colonne "pct_part_prix" au jeu de données, indiquant le pourcentage 
    de la part du prix obtenu par chaque lauréat
    
    Args:
        donnees
        
    Returns:
        None: La fonction remplace directement la liste de dictionnaires en ajoutant 
        une nouvelle clé "pct_part_prix" pour chaque lauréat
    """
    for laureat in donnees :
        part = laureat["prize_share"].split("/")[-1]
        pct_part = 100 / int(part)
        laureat['pct_part_prix'] = pct_part

#################################################################
############## Fonctions de calcul de statistiques  ########
#################################################################

# Fonction écrite 
def pourcentage_hommes_vs_femmes(donnees):
    """
    Calcule le pourcentage de lauréats masculins et féminins.

    Args:
        donnees (list): Liste de dictionnaires

    Returns:
        dict: Dictionnaire avec les pourcentages pour les clés 'Homme' et 'Femme'.
    """
    colonne_sex = recuperer_colonne (donnees, "sex") 
    n1 = colonne_sex.count("Male")
    n2 = colonne_sex.count("Female")
    N = n1 + n2
    pourcentage_hommes = round((n1/N) * 100, 2)
    pourcentage_femmes= round((n2/N) * 100, 2)
    return {'Homme': pourcentage_hommes, 'Femmes': pourcentage_femmes}

# Fonction complétée 
def plus_jeune_plus_vieux(donnees):
    """
    Trouve les lauréats du prix Nobel les plus jeunes et les plus âgés au moment de
    la réception de leur prix
    Args:
        donnees (list): Liste de dictionnaires

    Returns:
        dict: Un dictionnaire contenant les informations du plus jeune
        et du plus vieux lauréat. Le dictionnaire a la structure suivante :
              {
                  "plus_jeune": {"nom": str, "age": int, "pays": str, "prix": str},
                  "plus_vieux": {"nom": str, "age": int, "pays": str, "prix": str}
              }
              """
    
    # Filtrer les lauréats avec un âge défini
    laureats_avec_age = [laureat for laureat in donnees if laureat["age_au_prix"] is not None]

    # Préparer les résultats à compléter
    resultat = {
        "plus_jeune": {
            "nom" : "",
            "age" : 0,
            "pays" : "",
            "prix" : ""
        },
        "plus_vieux": {
            "nom" : "",
            "age" : 0,
            "pays" : "",
            "prix" : ""
        }
    }
    col_age = recuperer_colonne(laureats_avec_age, "age_au_prix")
    petit = min(col_age)
    grand = max(col_age)
    for laureat in donnees :
        if laureat["age_au_prix"]== petit:
            resultat["plus_jeune"] = {
                "nom": laureat["full_name"],
                "age": laureat["age_au_prix"],
                "pays": laureat["birth_country_current"],
                "prix": laureat["prize"]
                }
        if laureat["age_au_prix"]== grand:
            resultat["plus_vieux"] = {
                "nom": laureat["full_name"],
                "age": laureat["age_au_prix"],
                "pays": laureat["birth_country_current"],
                "prix": laureat["prize"]
                }
    return resultat
             
    
# CODE COMPLET À NE PAS MODIFIER
def nombre_prix_par_critere(donnees, critere):
    """
    Compte le nombre de prix Nobel en fonction du critère spécifié,
    en excluant les valeurs None, "N/A" et "Inconnue".

    Args:
        donnees (list): Liste de dictionnaires 
        critere (str): le nom de la colonne utilisé pour le regroupement de valeurs.

    Returns:
        dict: Un dictionnaire avec les comptes basés sur le critère spécifié,
        en excluant les valeurs non pertinentes.
    """
    dico_nbre_items = {}
    valeurs_a_exclure = ["N/A", "Inconnue", None]  # Liste des valeurs à ignorer

    # Compter les prix par critere
    col_de_critere = recuperer_colonne(donnees, critere)
    for item in col_de_critere:
        # Vérifie si l'élément n'est pas dans les valeurs à exclure
        if item not in valeurs_a_exclure:
            if item not in dico_nbre_items:
                dico_nbre_items[item] = 0
            dico_nbre_items[item] += 1
    return dico_nbre_items

# Fonction utilitaire écrite 
def calculeur_top(donnees, critere, n) :
    """
    Permet de trouver le top n suivant un critère donné en excluant les valeurs None, "N/A" et "Inconnue" 

    Args :
        donnees(list) :  liste de dictionnaires 
        critere (str) : le critère du top 
        n (int) : le nombre d'éléments voulus

    Returns  : 
        list : Une liste de listes de la forme [element_du_critere, nombre de prix] 
    """
    
    
    dico_critere = nombre_prix_par_critere(donnees, critere)

    # Réupération des nombres de prix pour le critère
    liste_nb_prix = list(dico_critere.values())

    # Tri en ordre décroissant
    liste_nb_prix.sort(reverse = True)

    # Création d'une liste qui va contenir le résultat final 
    liste_nb_prix_critere = []

    # On parcours les n premiers éléments de la liste et on récupère lesinformations du critère correspindantes.

    for nb_prix in liste_nb_prix[:n] : 
        for key, value in dico_critere.items() :
            if value == nb_prix and [key, value] not in liste_nb_prix_critere:
                liste_nb_prix_critere.append([key, value])

    return liste_nb_prix_critere[:n]

# Fonction écrite 
def top20_pays_avec_plus_de_prix(donnees):
    """
    Affiche les 20 pays ayant remporté le plus de prix Nobel.

    Args:
        donnees (list): Liste de dictionnaires 

    Returns:
        list: Liste de listes [pays, nombre de prix] triée par ordre décroissant 
        du nombre de prix.
    """
    top_20_pays = calculeur_top(donnees, "birth_country_current",20)

    return top_20_pays

# Fonction écrite 
def top_n_organisations_avec_plus_de_prix(donnees, n=5):
    """
    Affiche les 'n' organisations ayant remporté le plus de prix Nobel.

    Args:
        donnees (list): Liste de dictionnaires 
        n (int): Nombre d'organisations à afficher dans le top. Par défaut, 5.

    Returns:
        list: Liste de listes [organisation, nombre de prix] triée par ordre 
        décroissant du nombre de prix.
    """
    # Récupération des données concernant uniquement les organisations (filtrage des données)
    donnees_organisation = [ligne for ligne in donnees if ligne["organization_name"]!="N/A"]

    # Calcul du top 
    top_n_organisations = calculeur_top(donnees_organisation, "organization_name", n)

    return top_n_organisations 

# Fonction écrite 
def ville_avec_plus_de_prix(donnees):
    """
    Trouve la ville ayant le plus de prix Nobel.

    Args:
        donnees (list): Liste de dictionnaires 
    Returns:
        tuple: Liste contenant la ville et le nombre de prix [ville, nombre de prix].
    """
    # Récupération des données concernant uniquement les organisations 
    donnees_organisation = [ligne for ligne in donnees if ligne["organization_name"]!="N/A"]

    # Détermination de la ville avec le plus de prix en faisant un top 1
    top_villes = calculeur_top(donnees_organisation, "organization_city", 1)
    return top_villes[0]

# Fonction écrite 
def laureats_plusieurs_prix(donnees) :
    """
    Renvoie les lauréats ayant reçu le prix Nobel plusieurs fois 

    Args:
        donnees (list): Liste de dictionnaires 
    Returns:
        dict: Un dictionnaire où les clés sont les noms des lauréats ayant reçu 
        plusieurs prix et les valeurs sont le nombre de prix remportés.
    """

    # Récupération  des nombres de prix par lauréat 
    laureats_nb_prix = nombre_prix_par_critere(donnees, "full_name")

    # Dictionnaire par compréhension contenant les lauréats ayant plus d'un prix 
    laureats_plusieurs_prix = {key : value  for key, value in laureats_nb_prix.items() if value > 1}

    return laureats_plusieurs_prix


#################################################################
############## Écriture dans des fichiers CSV, Excel et JSON
#################################################################
def generer_dico_stats(donnees):
    """
    Génère un dictionnaire de statistiques à partir du jeu de données valide 

    Args:
        donnees (list): Une liste de dictionnaires 
    Returns:
        dict: Un dictionnaire contenant les statistiques calculées auparavant
    """
    # Générez les statistiques à partir des données Nobel
    statistiques = {
        "val_manquantes": total_val_manquantes_par_col(donnees),
        "prct_h_f": pourcentage_hommes_vs_femmes(donnees),
        "laureat_plus_jeune_et_vieux": plus_jeune_plus_vieux(donnees),
        "nbre_prix_par_categ": nombre_prix_par_critere(donnees, "category"),
        "nbre_prix_par_sexe": nombre_prix_par_critere(donnees, "sex"),
        "nbre_prix_par_pays": nombre_prix_par_critere(donnees, "birth_country_current"),
        "top20_pays_plus_prix": top20_pays_avec_plus_de_prix(donnees),
        "topN_org_plus_prix": top_n_organisations_avec_plus_de_prix(donnees, 10),
        "ville_plus_prix": ville_avec_plus_de_prix(donnees),
        "laureats_a_plus_prix": laureats_plusieurs_prix(donnees)
    }

    return statistiques
#################################################################
############## Écriture dans des fichiers CSV, Excel et JSON
#################################################################

def sauvegarder_dans_json(nom_fichier, dico_stats):
    """
    Sauvegarde un dictionnaire de statistiques dans un fichier JSON.

    Args:
        nom_fichier (str): Le nom du fichier JSON dans lequel
        on sauvegarde les statistiques.
        dico_stats (dict): Le dictionnaire de statistiques à sauvegarder.

    Returns:
        None    
    """
    with open(nom_fichier, 'w') as json_file:
        # Ajout de l'indentation pour une meilleure lisibilité
        json.dump(dico_stats, json_file, indent=4)
    

def sauvegarder_dans_excel(nom_fichier, dico_stats):
    """
    Sauvegarde un dictionnaire de statistiques dans un fichier Excel. 
    Chaque catégorie (clé) du dictionnaire est sauvegardée dans une feuille distincte.

    Args:
        nom_fichier (str): Le nom du fichier Excel où les données seront sauvegardées.
        dico_stats (dict): Le dictionnaire contenant les statistiques à sauvegarder. 

    Returns:
        None
    """
    # Créer un nouveau classeur Excel
    classeur = openpyxl.Workbook()

    # Itérer sur les différentes catégories du dictionnaire de statistiques
    for titre, sous_dico in dico_stats.items():
        # Créer une nouvelle feuille dans le classeur pour chaque catégorie, 
        # en lui donnant comme nom le titre de la catégorie ou la clé
        feuille = classeur.create_sheet(title=titre)

        # Vérifier si sous_dico est un dictionnaire
        if isinstance(sous_dico, dict):
            for sous_titre, valeur in sous_dico.items():
                # Si la valeur est aussi un dictionnaire, traiter chaque clé
                if isinstance(valeur, dict):
                    feuille.append([sous_titre] + list(valeur.keys()))
                    feuille.append([''] + list(valeur.values()))
                else:
                    feuille.append([sous_titre, valeur])
        elif isinstance(sous_dico, list):
            # Vérifier si c'est une liste de listes
            if sous_dico and isinstance(sous_dico[0], list):
                for ligne in sous_dico:
                    feuille.append(ligne)
            else:
                # C'est une liste simple, traiter chaque élément comme une ligne
                for valeur in sous_dico:
                    feuille.append([valeur])

    # Supprimer la feuille par défaut si elle est vide et n'a pas été remplacée
    if 'Sheet' in classeur.sheetnames:
        classeur.remove(classeur.active)

    # Sauvegarder le classeur dans le fichier spécifié
    classeur.save(nom_fichier)

# Fonction complétée
def sauvegarder_dans_csv(nom_fichier, dico_stats):
    """
    Sauvegarde un dictionnaire de statistiques dans un fichier CSV

    Args:
        nom_fichier (str): Le nom du fichier CSV où les données seront enregistrées.
        dico_stats (dict): Le dictionnaire contenant les statistiques à sauvegarder.

    Cette fonction crée un fichier CSV et écrit les données directement à partir du dictionnaire,
    sans vérifications supplémentaires pour les types de données complexes comme les listes ou les sous-dictionnaires.
    """
    with open(nom_fichier, mode='w', newline='', encoding='utf-8') as fichier:
        ecrivain = csv.writer(fichier)
        ecrivain.writerow(['Catégorie', 'Sous-Catégorie', 'Valeur'])  # En-têtes des colonnes
        liste_stats = []
        
        for titre, sous_dico in dico_stats.items() :
            liste_stats.append(["***"+titre])
            # Vérifier si sous_dico est un dictionnaire
            # Pour les stats comme total_val_manquantes_par_col et plus_jeune_plus_vieux 
            if isinstance(sous_dico, dict):
                for sous_titre, valeur in sous_dico.items():
                    # Si la valeur est aussi un dictionnaire, traiter chaque clé
                    # Pour les stats concerant le plus jeune et le plus vieux 
                    if isinstance(valeur, dict):
                        liste_stats.append([sous_titre] + list(valeur.keys()))
                        liste_stats.append([''] + list(valeur.values()))
                    # Pour les stats comme total_val_manquantes_par_col
                    else :
                        liste_stats.append([sous_titre, valeur])

            # Pour les stats comme le top20_pays_plus_prix qui est une liste de listes  

            elif isinstance(sous_dico, list):
                # Vérifier si c'est une liste de listes
                if sous_dico and isinstance(sous_dico[0], list):
                    for ligne in sous_dico:
                        liste_stats.append(ligne)

            # Pour les stats comme le pourcentage_hommes_vs_femmes
            else :
                # C'est une liste simple, traiter chaque élément comme une ligne
                for valeur in sous_dico:
                    liste_stats.append([valeur])

        ecrivain.writerows(liste_stats)

    

     

##################################################################
###### Programme principal pour tester vos fonctions
##################################################################

if __name__ == "__main__":
    lst_laureats = lecture_fichier("prix_nobel_donnees.csv")
    print("Ligne 60 du jeu de donnée : \n ",lst_laureats[60])
    col_date_naiss = recuperer_colonne (lst_laureats, "birth_date")
    print("\nLes 10 premiers éléments de la colonne date_naissance : \n ",col_date_naiss[:10])
    print("\nLe nombre de valeurs manquantes de la colonne date de naissance : \n",compter_nbre_val_manquantes (col_date_naiss))
    print("\nTotal valeurs manquantes par colonnes : \n",total_val_manquantes_par_col(lst_laureats))
    remplacer_val_manquantes(lst_laureats, "sex")
    col_sex = recuperer_colonne (lst_laureats, "sex")
    print("\nLes 40 premiers éléments de la colonne sex \n",col_sex[:40])
    convertir_col_en_numerique(lst_laureats, "year")
    print("\nLes 10 premiers éléments de la colonne yaear après conversion : \n", recuperer_colonne (lst_laureats, "year")[:10])
    creer_jeu_donnees_valide(lst_laureats)
    print("\nTotal valeurs manquantes après avoir converti en jeu valide : \n",total_val_manquantes_par_col(lst_laureats))
    ajouter_col_age_au_prix(lst_laureats)
    print("\nAprès ajout de l'âge : \n",recuperer_colonne (lst_laureats, "age_au_prix")[:20])
    ajouter_col_pct_part_prix(lst_laureats)
    print("\nAprès ajout des pourcentages : \n",recuperer_colonne (lst_laureats, "pct_part_prix")[:20])
    print("\nPourcentages d'homme et femme : ",pourcentage_hommes_vs_femmes(lst_laureats))
    print("\nPlus jeune et plus vieux : \n",plus_jeune_plus_vieux(lst_laureats))
    print("\nTop 20 des pays avec le plus de prix : \n",top20_pays_avec_plus_de_prix(lst_laureats))
    print("\nLe top 10 des organisations lauréats : ")
    print(top_n_organisations_avec_plus_de_prix(lst_laureats,10))
    print("\nLes villes avec le plus de prix : ")
    print(ville_avec_plus_de_prix(lst_laureats))
    print("\nLauréats avec plusieurs prix : ")
    print(laureats_plusieurs_prix(lst_laureats))
    # Variable contenant les statistiques des lauréatss
    stats_laureats = generer_dico_stats(lst_laureats)
    sauvegarder_dans_json("statistiques_json.json", stats_laureats)
    sauvegarder_dans_csv("statistiques_csv.csv",stats_laureats)
