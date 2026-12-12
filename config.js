// Zones de chauffage : les libellés doivent correspondre aux mots-clés des zones dans l'app
// Optimum Chauffage (onglet Zones). Modifiez cette liste si vous ajoutez ou renommez une zone.
window.OC_CONFIG = {
  zones: ['Étage Z1', 'Étage Z2', 'RDC Z1', 'RDC Z2'],
  heat: {word: 'Chauffage', min: 12, max: 24, def: 20},     // mot-clé et plage de consigne en chauffage
  cool: {word: 'Clim', allWord: 'Climatisation', min: 20, max: 30, def: 25},
};
