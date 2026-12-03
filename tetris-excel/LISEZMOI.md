# Jeux pour Excel (macros VBA)

| Fichier | Macro à lancer | Feuille créée |
|---|---|---|
| `Tetris.bas` | `Tetris` | Tetris |
| `SpaceInvaders.bas` | `SpaceInvaders` | Invaders |
| `Demineur.bas` | `Demineur` | Demineur |
| `Mastermind.bas` | `Mastermind` | Mastermind |

## Installation dans un classeur .xlsb

1. Ouvrez Excel et créez un nouveau classeur.
2. Appuyez sur `Alt+F11` pour ouvrir l'éditeur VBA.
3. Menu **Fichier > Importer un fichier...** : importez un ou plusieurs fichiers `.bas` (ils peuvent cohabiter dans le même classeur).
4. Enregistrez au format **Classeur Excel binaire (*.xlsb)**.
5. `Alt+F8`, choisissez la macro, puis **Exécuter**.

Les macros doivent être activées. Excel pour Windows est nécessaire (32 ou 64 bits), car les jeux lisent le clavier et la souris avec l'API Windows. Pendant une partie, Excel ignore la saisie normale ; **Échap** quitte le jeu et rend la main.

## Tetris
Flèches gauche/droite : déplacer · Haut ou X : rotation · Z ou W : rotation inverse · Bas : descente rapide · Espace : chute immédiate · P : pause.

## Space Invaders
Flèches gauche/droite : déplacer · Espace ou Haut : tirer · P : pause.
Il y a 40 aliens par vague, et ils accélèrent à mesure qu'ils sont détruits. Le joueur a 4 boucliers destructibles, une soucoupe bonus passe de temps en temps, et il a 3 vies. Chaque nouvelle vague commence plus bas et va plus vite.

## Démineur
3 niveaux : Débutant 9×9, Intermédiaire 16×16, Expert 30×16.
Souris : clic gauche pour découvrir, clic droit pour poser un drapeau ; un clic sur un chiffre découvre les cases autour si les drapeaux sont posés.
Clavier : flèches, Espace pour découvrir, F pour un drapeau, N pour changer de niveau.
La première case découverte n'est jamais une mine. Le meilleur temps est enregistré pour chaque niveau.

## Mastermind
Il faut trouver 4 couleurs parmi 6, en 10 essais. Une même couleur peut apparaître plusieurs fois.
Touches 1 à 6 ou clic sur la palette pour ajouter une couleur, Retour arrière ou « Effacer » pour en enlever une, Entrée ou « Valider » pour valider.
Un pion rouge indique une bonne couleur à la bonne place, un pion blanc une bonne couleur mal placée.

Les records sont enregistrés dans le classeur. Pensez à sauvegarder.
