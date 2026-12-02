# Tetris pour Excel (macro VBA)

Le jeu est entièrement codé en VBA dans `Tetris.bas`. Une fois lancée, la macro crée une feuille **Tetris** et le jeu démarre dessus.

## Installation dans un classeur .xlsb

1. Ouvrez Excel et créez un nouveau classeur.
2. Appuyez sur `Alt+F11` pour ouvrir l'éditeur VBA.
3. Menu **Fichier > Importer un fichier...** et choisissez `Tetris.bas`.
4. Fermez l'éditeur et enregistrez le classeur au format **Classeur Excel binaire (*.xlsb)**.
5. Lancez le jeu : `Alt+F8`, choisissez **Tetris**, puis **Exécuter**.

Les macros doivent être activées. Il faut Excel pour Windows (32 ou 64 bits) : le jeu utilise l'API Windows pour lire le clavier.

## Commandes

| Touche | Action |
|---|---|
| Gauche / Droite | déplacer |
| Haut ou X | rotation horaire |
| Z ou W | rotation anti-horaire |
| Bas | descente rapide (+1 point par ligne) |
| Espace | chute immédiate (+2 points par ligne) |
| P | pause |
| Échap | quitter |
| Entrée (après un Game Over) | rejouer |

## Fonctionnalités

- Les 7 pièces, chacune de sa couleur, tirées par « sac de 7 »
- Une pièce fantôme montre où la pièce va tomber
- Aperçu de la pièce suivante
- Score : 100, 300, 500 ou 800 points selon le nombre de lignes, multiplié par le niveau
- Le niveau monte toutes les 10 lignes et le jeu accélère
- Petit délai avant que la pièce posée ne se bloque, et décalage contre les murs lors des rotations
- Le record est enregistré dans le classeur (pensez à sauvegarder)
