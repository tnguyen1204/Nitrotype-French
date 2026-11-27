"""Génère le fichier phrases.xlsx avec des exemples de phrases françaises.
Modifiez ce fichier ou éditez directement phrases.xlsx pour ajouter vos propres phrases.
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

PHRASES = [
    # Phrases courtes
    "Le chat dort sur le canapé.",
    "Bonjour, comment allez-vous aujourd'hui ?",
    "J'aime manger des croissants chauds le matin.",
    "Paris est la capitale de la France.",
    "Les enfants jouent dans le parc après l'école.",
    "Le soleil brille et les oiseaux chantent.",
    "Il fait beau aujourd'hui, allons nous promener.",
    "Le chien court dans le jardin avec joie.",
    "Nous regardons un film à la maison ce soir.",
    "La voiture rouge est garée devant la maison.",
    # Phrases moyennes
    "La France est un beau pays riche en culture et en histoire.",
    "Le train part à huit heures précises de la gare centrale.",
    "Nous travaillons ensemble pour réussir nos projets communs.",
    "La programmation informatique est une compétence très utile.",
    "Un coucher de soleil illumine magnifiquement le ciel en orange.",
    "Le vent souffle fort sur les montagnes enneigées du nord.",
    "Elle lit un roman policier passionnant près de la cheminée.",
    "Les fleurs du jardin embaument délicatement l'air du printemps.",
    "Le café chaud réchauffe agréablement les mains par temps froid.",
    "Chaque jour est une nouvelle occasion d'apprendre quelque chose.",
    # Phrases longues
    "Il faut pratiquer régulièrement chaque jour pour progresser rapidement en dactylographie.",
    "La musique adoucit les mœurs et calme les esprits en toutes circonstances.",
    "Les étoiles brillent intensément dans le ciel nocturne lors des nuits claires.",
    "Le voyage forme la jeunesse et élargit considérablement les horizons de chacun.",
    "La bibliothèque municipale offre un large choix de livres pour tous les âges.",
    "Les nouvelles technologies transforment profondément notre façon de travailler et de communiquer.",
    "Le marché du dimanche matin est animé et coloré dans le centre-ville.",
    "La cuisine française est reconnue dans le monde entier pour sa finesse.",
    "Les élèves préparent soigneusement leurs examens de fin d'année avec leurs professeurs.",
    "Le sport est essentiel pour maintenir une bonne santé physique et mentale.",
    # Phrases avec caractères spéciaux français
    "L'été dernier, nous avons visité la côte d'Azur avec toute la famille.",
    "À l'école, les élèves apprennent à lire, écrire et calculer dès le plus jeune âge.",
    "Le musée d'Orsay présente des œuvres impressionnistes de grande valeur artistique.",
    "Être heureux, c'est souvent apprécier les petites choses du quotidien.",
    "L'entreprise a décidé d'investir davantage dans la recherche et le développement.",
    "Grâce à ses efforts, il a réussi à obtenir son diplôme avec mention.",
    "Les résultats des élections présidentielles seront annoncés demain matin à la radio.",
    "La réunion d'équipe est prévue à quatorze heures dans la salle de conférence.",
    "Les châteaux de la Loire attirent des milliers de touristes chaque année.",
    "L'intelligence artificielle révolutionne de nombreux secteurs économiques et industriels.",
]

def create_phrases_xlsx():
    wb = Workbook()
    ws = wb.active
    ws.title = "Phrases"

    # En-tête
    ws["A1"] = "Phrases pour NitroType FR"
    ws["A1"].font = Font(bold=True, size=13, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="1A3C7A")
    ws["A1"].alignment = Alignment(horizontal="center")
    ws.column_dimensions["A"].width = 85

    # Phrases
    for i, phrase in enumerate(PHRASES, start=2):
        ws[f"A{i}"] = phrase
        ws[f"A{i}"].alignment = Alignment(horizontal="left")
        if i % 2 == 0:
            ws[f"A{i}"].fill = PatternFill("solid", fgColor="EEF2FF")

    wb.save("phrases.xlsx")
    print(f"OK - phrases.xlsx cree avec {len(PHRASES)} phrases.")
    print("  Vous pouvez modifier ce fichier Excel pour ajouter vos propres phrases.")
    print("  (Une phrase par ligne, colonne A)")


if __name__ == "__main__":
    create_phrases_xlsx()
