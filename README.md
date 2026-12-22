# Alerte espace disque en PowerShell (gratuit, en français)

Un script PowerShell **gratuit** qui contrôle l'espace libre des disques de vos serveurs et postes Windows, génère un **rapport HTML coloré** et vous **envoie un e-mail** dès qu'un disque se remplit.

![Aperçu du rapport](apercu-rapport.png)

## Ce que fait le script

- Contrôle **un ou plusieurs ordinateurs**, ou **tous les ordinateurs d'une OU Active Directory**.
- Classe chaque disque : **OK**, **Attention** (moins de 20 % libre) ou **Critique** (moins de 10 % libre). Les seuils sont réglables, en % ou en Go.
- Envoie l'**alerte e-mail seulement s'il y a un problème** : pas de mail inutile chaque matin.
- Signale les **ordinateurs injoignables**.
- Peut renvoyer un **code de sortie** (0, 1, 2 ou 3) pour votre outil de supervision ou le Planificateur de tâches.
- **Lecture seule** : le script ne modifie rien sur les machines contrôlées.
- Compatible **Windows PowerShell 5.1 et PowerShell 7**. Aucun module à installer (le module ActiveDirectory sert seulement pour l'option `-DepuisAD`).

## Utilisation

Téléchargez `Get-PKEspaceDisque.ps1`, puis dans PowerShell :

```powershell
# Ordinateur local
.\Get-PKEspaceDisque.ps1

# Deux serveurs, avec alerte e-mail en cas de problème
.\Get-PKEspaceDisque.ps1 -Ordinateurs "SRV-FIC01","SRV-APP01" -SeuilCritiqueGo 20 `
    -ServeurSmtp "smtp.pme.local" -Expediteur "alertes@pme.fr" -Destinataires "support@pme.fr"

# Tous les serveurs d'une OU, avec code de sortie pour la supervision
.\Get-PKEspaceDisque.ps1 -DepuisAD -SearchBase "OU=Serveurs,OU=PME,DC=domaine,DC=local" -CodeSortie
```

L'aide complète, en français, est intégrée au script :

```powershell
Get-Help .\Get-PKEspaceDisque.ps1 -Full
```

> Si Windows bloque le script téléchargé : clic droit sur le fichier → **Propriétés** → cochez **Débloquer**, ou lancez `Unblock-File .\Get-PKEspaceDisque.ps1`.

**Conseil :** planifiez-le chaque matin (ou toutes les heures) avec le Planificateur de tâches, et vous ne serez plus jamais surpris par un disque plein.

## Envie d'aller plus loin ?

Ce script fait partie du **Kit Admin Windows / PME** : **10 scripts PowerShell + 6 modèles Word/Excel**, tout en français, testé sur Windows Server 2025 et 2022.

Arrivée et départ des utilisateurs AD, comptes inactifs, mots de passe qui expirent, inventaire du parc vers Excel (sans Excel installé), nettoyage des postes, contrôle des sauvegardes, audit des droits des partages, mises à jour manquantes, et des modèles prêts à remplir : charte informatique, PRA simplifié, checklist arrivée/départ…

👉 **[Découvrir le kit complet (19 €)](https://poshkit.gumroad.com/l/kit-admin-windows-pme)**

## Licence

Gratuit pour un usage personnel et professionnel, y compris en entreprise. Vous pouvez le modifier pour vos besoins. La revente et la republication sont interdites : voir [LICENCE.md](LICENCE.md).

© 2026 PoshKit
