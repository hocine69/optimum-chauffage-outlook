// Réglages publics du complément. Aucune donnée personnelle ici : la liste des pièces est saisie
// dans le panneau (bouton « ⚙ Pièces ») et enregistrée dans les paramètres du complément de la
// boîte Outlook de l'utilisateur (roamingSettings), visibles de lui seul.
window.OC_CONFIG = {
  heat: {word: 'Chauffage', min: 12, max: 24, def: 20},     // mot-clé et plage de consigne en chauffage
  cool: {word: 'Clim', allWord: 'Climatisation', min: 20, max: 30, def: 25},
};
