# Consigne chauffage – complément Outlook

Complément Outlook qui compose le titre des événements de chauffage et de climatisation
selon la syntaxe lue par l'app **Optimum Chauffage** (contrôleur Wiser for KNX / LogicMachine) :

- `Chauffage RDC Z2 19°`, `Clim RDC Z2 24°` : une zone ;
- `Chauffage 20°`, `Climatisation 25°` : toutes les zones.

Le complément ne fait aucun appel réseau : il lit et modifie uniquement le titre de l'événement ouvert.

Installation : voir la page https://hocine69.github.io/optimum-chauffage-outlook/
(Outlook → Applications → Compléments → Ajouter un complément personnalisé → À partir d'un fichier → `manifest.xml`).

Pièces : saisies dans le panneau (⚙ Pièces) et enregistrées dans les paramètres du complément de la boîte Outlook (roamingSettings). Aucune donnée personnelle dans ce dépôt.
