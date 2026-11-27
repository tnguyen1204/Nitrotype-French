# NitrotypeFR 🏎️

Une version française de [Nitrotype](https://www.nitrotype.com/) — jeu de course de frappe au clavier avec vos propres phrases personnalisées.

## Fonctionnalités

- **Phrases personnalisées** : chargées depuis un fichier Excel (`phrases.xlsx`)
- **Course contre un bot** : 3 niveaux de difficulté
  - Facile — 7 mots/minute
  - Moyen — 20 mots/minute
  - Difficile — 30 mots/minute
- **Mécanique stricte** : seule la bonne lettre avance le curseur, aucun retour arrière possible
- **WPM en temps réel** : vitesse de frappe affichée pendant et après la course
- **Voitures F1 chromées** : avec couleurs d'équipe distinctives (bleu vs rouge)
- **Classement final** : temps et WPM pour le joueur et le bot
- **Bouton menu** : retour au menu principal avec confirmation pendant la course

## Prérequis

- Python 3.10+
- Windows (pour le `.exe`)

## Installation

```bat
setup.bat
```

Ce script crée l'environnement virtuel, installe les dépendances et génère un fichier `phrases.xlsx` d'exemple.

## Lancer le jeu

```bat
run.bat
```

## Compiler en .exe

```bat
build_exe.bat
```

Le fichier `NitroTypeFR.exe` sera créé dans le dossier `dist/`. Il est autonome et peut être copié sur n'importe quel PC Windows sans Python.

> **Note :** pour personnaliser les phrases sur un autre PC, placez votre `phrases.xlsx` dans le même dossier que l'`.exe`.

## Personnaliser les phrases

Éditez `phrases.xlsx` : une phrase par ligne dans la première colonne. Les caractères non typables (`œ`, `æ`, guillemets typographiques, tirets em…) sont automatiquement convertis en équivalents ASCII.

## Structure du projet

```
Nitrotype/
├── main.py              # Jeu principal (Pygame)
├── create_phrases.py    # Génère phrases.xlsx d'exemple
├── phrases.xlsx         # Phrases de course (personnalisable)
├── requirements.txt     # Dépendances Python
├── setup.bat            # Installation
├── run.bat              # Lancement
└── build_exe.bat        # Compilation .exe
```

## Dépendances

- [pygame](https://www.pygame.org/) >= 2.5.0
- [openpyxl](https://openpyxl.readthedocs.io/) >= 3.1.0
- [pyinstaller](https://pyinstaller.org/) >= 6.0.0
