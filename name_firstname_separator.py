import pandas as pd
import re
import sys

def separer_nom_prenoms(nom_complet):
    """
    Sépare un nom complet en nom (mots en majuscules) et prénoms (le reste)
    
    Args:
        nom_complet (str): Le nom complet à séparer
    
    Returns:
        tuple: (nom, prenoms)
    """
    if pd.isna(nom_complet) or nom_complet.strip() == "":
        return "", ""
    
    # Nettoyer la chaîne
    nom_complet = str(nom_complet).strip()
    
    # Séparer par les espaces
    mots = nom_complet.split()
    
    noms = []
    prenoms = []
    
    for mot in mots:
        # Nettoyer le mot des caractères spéciaux en début/fin
        mot_propre = re.sub(r'^[^\w]+|[^\w]+$', '', mot)
        
        if not mot_propre:
            continue
            
        # Vérifier si le mot est en majuscules (au moins 2 lettres)
        if len(mot_propre) >= 2 and mot_propre.isupper() and mot_propre.isalpha():
            noms.append(mot_propre)
        else:
            prenoms.append(mot)
    
    return " ".join(noms), " ".join(prenoms)

def traiter_fichier_excel(chemin_fichier, nom_colonne="Nom et prénoms", feuille=0):
    """
    Traite un fichier Excel pour séparer les noms et prénoms
    
    Args:
        chemin_fichier (str): Chemin vers le fichier Excel
        nom_colonne (str): Nom de la colonne contenant les noms complets
        feuille (int or str): Index ou nom de la feuille à traiter
    
    Returns:
        pandas.DataFrame: DataFrame avec les colonnes séparées
    """
    try:
        # Lire le fichier Excel
        df = pd.read_excel(chemin_fichier, sheet_name=feuille)
        
        # Vérifier que la colonne existe
        if nom_colonne not in df.columns:
            print(f"Erreur: La colonne '{nom_colonne}' n'existe pas.")
            print(f"Colonnes disponibles: {list(df.columns)}")
            return None
        
        # Appliquer la séparation
        df[['Nom', 'Prénoms']] = df[nom_colonne].apply(
            lambda x: pd.Series(separer_nom_prenoms(x))
        )
        
        return df
        
    except FileNotFoundError:
        print(f"Erreur: Le fichier '{chemin_fichier}' n'a pas été trouvé.")
        return None
    except Exception as e:
        print(f"Erreur lors du traitement: {str(e)}")
        return None

def main():
    """Fonction principale du script"""
    
    # Configuration - Modifiez ces valeurs selon vos besoins
    FICHIER_ENTREE = "Liste du Personnel OTG et Contacts 25082025.xlsx"  # Changez par le nom de votre fichier
    NOM_COLONNE = "NOM et PRENOMS"         # Changez par le nom exact de votre colonne
    FEUILLE = 0                            # Index de la feuille (0 pour la première)
    FICHIER_SORTIE = "separation.xlsx"       # Nom du fichier de sortie
    
    print("=== Séparateur Nom/Prénoms ===")
    print(f"Traitement du fichier: {FICHIER_ENTREE}")
    print(f"Colonne à traiter: {NOM_COLONNE}")
    print("-" * 40)
    
    # Traiter le fichier
    df_resultat = traiter_fichier_excel(FICHIER_ENTREE, NOM_COLONNE, FEUILLE)
    
    if df_resultat is not None:
        # Afficher un aperçu des résultats
        print("Aperçu des résultats:")
        colonnes_affichage = [NOM_COLONNE, 'Nom', 'Prénoms']
        print(df_resultat[colonnes_affichage].head(10).to_string(index=False))
        
        # Sauvegarder le résultat
        df_resultat.to_excel(FICHIER_SORTIE, index=False)
        print(f"\n✅ Fichier sauvegardé: {FICHIER_SORTIE}")
        print(f"Nombre de lignes traitées: {len(df_resultat)}")
    
def test_exemples():
    """Fonction de test avec des exemples"""
    exemples = [
        "DUPONT Jean-Marie",
        "MARTIN Marie Claire",
        "BERNARD DURAND Pierre",
        "LECLERC Sophie",
        "PETIT-JEAN Marc Antoine",
        "DUVAL DE LA ROSE Catherine",
        "O'CONNOR Patrick",
        "DA SILVA José Maria",
        "VAN DER BERG Anna",
        "JEAN-BAPTISTE Michel"
    ]
    
    print("=== Tests avec exemples ===")
    print("Nom complet → Nom | Prénoms")
    print("-" * 50)
    
    for exemple in exemples:
        nom, prenoms = separer_nom_prenoms(exemple)
        print(f"{exemple:<25} → {nom:<15} | {prenoms}")

if __name__ == "__main__":
    # Décommenter la ligne suivante pour voir les exemples
    # test_exemples()
    
    # Exécuter le traitement principal
    main()