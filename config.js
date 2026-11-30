/* =====================================================================
   RÉGLAGES DE L'APPLICATION — à compléter une seule fois (voir le guide)
   Tant que clientId est vide, l'application s'ouvre en mode DÉMO
   avec des données d'exemple.
   ===================================================================== */
window.CABINET_CONFIG = {
  // Étape 2 du guide : identifiants de l'application déclarée dans Microsoft Entra
  clientId: "",   // « ID d'application (client) », ex. 1a2b3c4d-....
  tenantId: "",   // « ID de l'annuaire (locataire) », ex. 9f8e7d6c-....

  // Emplacement des dossiers clients dans SharePoint
  siteUrl: "https://montjoieavocats.sharepoint.com/sites/Montjoie-Avocats",
  rootPath: "General/Dossiers communs",

  // Nom affiché
  cabinet: "MontJoie Avocats",

  // Taux horaire par défaut (€ HT) proposé dans les nouveaux dossiers
  tauxDefaut: 250
};
