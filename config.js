/* =====================================================================
   RÉGLAGES DE L'APPLICATION — à compléter une seule fois (voir le guide)
   Tant que clientId est vide, l'application s'ouvre en mode DÉMO
   avec des données d'exemple.
   ===================================================================== */
window.CABINET_CONFIG = {
  // Étape 2 du guide : identifiants de l'application déclarée dans Microsoft Entra
  clientId: "6ca8c7cc-4833-444b-8e0d-1bcc5045219a",   // « ID d'application (client) », ex. 1a2b3c4d-....
  tenantId: "292055a9-575b-4e4f-b448-16a1e41c3c72",   // « ID de l'annuaire (locataire) », ex. 9f8e7d6c-....

  // Emplacement des dossiers clients dans SharePoint
  siteUrl: "https://montjoieavocats.sharepoint.com/sites/Montjoie-Avocats",
  rootPath: "General/Dossiers communs",

  // Nom affiché
  cabinet: "MontJoie Avocats",

  // Taux horaire par défaut (€ HT) proposé dans les nouveaux dossiers
  tauxDefaut: 250
};
