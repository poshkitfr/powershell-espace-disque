# ==============================================================================
#  PoshKit - Kit Admin Windows / PME
#  Script   : Get-PKEspaceDisque.ps1
#  Rôle     : Surveillance de l'espace disque (rapport + alerte e-mail)
#  Version  : 1.0.0 (2026-12-21)
#  Éditeur  : PoshKit - https://poshkit.fr
#  Licence  : © 2026 PoshKit. Tous droits réservés. Script GRATUIT :
#             usage et modification libres, y compris en entreprise.
#             Revente et republication interdites (voir LICENCE.md).
#  Source   : https://github.com/poshkitfr/powershell-espace-disque
#  Compat.  : Windows PowerShell 5.1 et PowerShell 7+
# ==============================================================================

<#
.SYNOPSIS
    Contrôle l'espace libre des disques de un ou plusieurs ordinateurs, classe
    chaque disque (OK / Attention / Critique) et envoie une alerte par e-mail.

.DESCRIPTION
    Get-PKEspaceDisque interroge les disques locaux (fixes) de chaque ordinateur
    via CIM/WMI (WinRM, puis DCOM en secours) et compare l'espace libre aux seuils :

      - Critique  : libre < SeuilCritiquePct (10 % par défaut)
                    ou libre < SeuilCritiqueGo (si indiqué)
      - Attention : libre < SeuilAttentionPct (20 % par défaut)
      - OK        : sinon

    Un rapport HTML coloré est enregistré. Si un serveur SMTP est indiqué, un
    e-mail est envoyé UNIQUEMENT s'il y a au moins un disque en Attention ou
    Critique (ou toujours, avec -ToujoursEnvoyer). Les ordinateurs injoignables
    sont signalés.

    Avec -CodeSortie, le script se termine avec le code 0 (tout va bien),
    1 (Attention), 2 (Critique) ou 3 (ordinateur injoignable) : pratique pour
    un outil de supervision ou le Planificateur de tâches.

.PARAMETER Ordinateurs
    Ordinateurs à contrôler (défaut : l'ordinateur local). Accepte le pipeline.

.PARAMETER DepuisAD
    Contrôle tous les ordinateurs actifs de l'AD (option -SearchBase).

.PARAMETER SearchBase
    Avec -DepuisAD : DN de l'OU à parcourir.

.PARAMETER SeuilAttentionPct
    Pourcentage d'espace libre sous lequel le disque passe en Attention (défaut : 20).

.PARAMETER SeuilCritiquePct
    Pourcentage d'espace libre sous lequel le disque passe en Critique (défaut : 10).

.PARAMETER SeuilCritiqueGo
    Espace libre minimal en Go (Critique en dessous), utile pour les gros disques.

.PARAMETER ExclureLecteurs
    Lecteurs à ignorer, par exemple "D:","E:".

.PARAMETER ServeurSmtp
    Serveur SMTP pour l'alerte (sans lui, aucun e-mail).

.PARAMETER Port
    Port SMTP (défaut : 25).

.PARAMETER Ssl
    Active STARTTLS/SSL.

.PARAMETER IdentifiantsSmtp
    Compte SMTP si le serveur exige une authentification.

.PARAMETER Expediteur
    Adresse d'expédition de l'alerte.

.PARAMETER Destinataires
    Adresse(s) qui reçoivent l'alerte.

.PARAMETER ToujoursEnvoyer
    Envoie le rapport même si tout est OK.

.PARAMETER Identifiants
    Compte à utiliser pour interroger les ordinateurs distants.

.PARAMETER DossierRapport
    Dossier du rapport HTML (défaut : sous-dossier "Rapports" à côté du script).

.PARAMETER CodeSortie
    Termine le script avec un code de sortie 0/1/2/3 (voir description).

.PARAMETER DossierJournal
    Dossier des journaux (défaut : sous-dossier "Journaux" à côté du script).

.EXAMPLE
    .\Get-PKEspaceDisque.ps1

    Contrôle les disques de l'ordinateur local et affiche le résultat.

.EXAMPLE
    .\Get-PKEspaceDisque.ps1 -Ordinateurs "SRV-FIC01","SRV-APP01" -SeuilCritiqueGo 20 `
        -ServeurSmtp "smtp.pme.local" -Expediteur "alertes@pme.fr" -Destinataires "support@pme.fr"

    Contrôle deux serveurs et envoie une alerte s'il y a un problème.

.EXAMPLE
    .\Get-PKEspaceDisque.ps1 -DepuisAD -SearchBase "OU=Serveurs,OU=PME,DC=lab,DC=local" -CodeSortie

    Contrôle tous les serveurs d'une OU ; le code de sortie indique le pire état.

.INPUTS
    System.String[] : noms d'ordinateurs.

.OUTPUTS
    PSCustomObject par disque : Ordinateur, Lecteur, Nom, Taille_Go, Libre_Go, Libre_Pct, Statut.

.NOTES
    Planification conseillée : toutes les heures ou chaque matin.
    Fichier enregistré en UTF-8 avec BOM.

.LINK
    https://poshkit.fr
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(ValueFromPipeline = $true, ValueFromPipelineByPropertyName = $true)]
    [Alias('Name', 'ComputerName', 'DNSHostName')]
    [string[]]$Ordinateurs = @($env:COMPUTERNAME),

    [switch]$DepuisAD,

    [string]$SearchBase,

    [ValidateRange(1, 99)]
    [int]$SeuilAttentionPct = 20,

    [ValidateRange(1, 99)]
    [int]$SeuilCritiquePct = 10,

    [ValidateRange(0, 100000)]
    [double]$SeuilCritiqueGo = 0,

    [string[]]$ExclureLecteurs,

    [string]$ServeurSmtp,

    [ValidateRange(1, 65535)]
    [int]$Port = 25,

    [switch]$Ssl,

    [System.Management.Automation.PSCredential]$IdentifiantsSmtp,

    [string]$Expediteur,

    [string[]]$Destinataires,

    [switch]$ToujoursEnvoyer,

    [System.Management.Automation.PSCredential]$Identifiants,

    [string]$DossierRapport,

    [switch]$CodeSortie,

    [string]$DossierJournal
)

begin {
    function Write-PKJournal {
        param(
            [Parameter(Mandatory = $true)][ValidateSet('INFO', 'OK', 'ATTENTION', 'ERREUR')][string]$Niveau,
            [Parameter(Mandatory = $true)][string]$Message
        )
        $ligne = '{0:yyyy-MM-dd HH:mm:ss} [{1}] {2}' -f (Get-Date), $Niveau, $Message
        try { [System.IO.File]::AppendAllText($script:FichierJournal, $ligne + [Environment]::NewLine, [System.Text.Encoding]::UTF8) }
        catch { Write-Warning "Impossible d'écrire dans le journal : $($_.Exception.Message)" }
        switch ($Niveau) {
            'INFO'      { Write-Verbose $ligne }
            'OK'        { Write-Host $ligne -ForegroundColor Green }
            'ATTENTION' { Write-Warning $ligne }
            'ERREUR'    { Write-Host $ligne -ForegroundColor Red }
        }
    }

    function ConvertTo-PKHtmlTexte {
        param($Texte)
        return ([string]$Texte).Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;').Replace('"', '&quot;')
    }

    function Send-PKMail {
        param([string[]]$A, [string]$Sujet, [string]$CorpsHtml)
        $message = New-Object System.Net.Mail.MailMessage
        try {
            $message.From = $Expediteur
            foreach ($d in $A) { $message.To.Add($d) }
            $message.Subject = $Sujet
            $message.SubjectEncoding = [System.Text.Encoding]::UTF8
            $message.Body = $CorpsHtml
            $message.BodyEncoding = [System.Text.Encoding]::UTF8
            $message.IsBodyHtml = $true
            $client = New-Object System.Net.Mail.SmtpClient($ServeurSmtp, $Port)
            $client.EnableSsl = [bool]$Ssl
            if ($IdentifiantsSmtp) { $client.Credentials = $IdentifiantsSmtp.GetNetworkCredential() }
            try { $client.Send($message) } finally { $client.Dispose() }
        }
        finally { $message.Dispose() }
    }

    $ErrorActionPreference = 'Stop'

    $racineScript = $PSScriptRoot

    if (-not $racineScript) { $racineScript = Split-Path -Parent $MyInvocation.MyCommand.Path }

    if (-not $DossierRapport) { $DossierRapport = Join-Path -Path $racineScript -ChildPath 'Rapports' }

    if (-not $DossierJournal) { $DossierJournal = Join-Path -Path $racineScript -ChildPath 'Journaux' }
    $debut = Get-Date
    [void][System.IO.Directory]::CreateDirectory($DossierJournal)
    $script:FichierJournal = Join-Path -Path $DossierJournal -ChildPath ('Get-PKEspaceDisque_{0:yyyyMMdd}.log' -f $debut)
    Write-PKJournal -Niveau INFO -Message "=== Début : contrôle de l'espace disque (attention < $SeuilAttentionPct %, critique < $SeuilCritiquePct %) ==="

    if ($SeuilCritiquePct -ge $SeuilAttentionPct) {
        Write-PKJournal -Niveau ERREUR -Message 'Le seuil critique doit être inférieur au seuil d''attention.'
        throw 'Le seuil critique doit être inférieur au seuil d''attention.'
    }
    if ($ServeurSmtp -and (-not $Expediteur -or -not $Destinataires)) {
        Write-PKJournal -Niveau ERREUR -Message 'Pour l''alerte e-mail, indiquez -Expediteur et -Destinataires.'
        throw 'Pour l''alerte e-mail, indiquez -Expediteur et -Destinataires.'
    }

    $cibles = New-Object System.Collections.Generic.List[string]
    if ($DepuisAD) {
        Import-Module ActiveDirectory -Verbose:$false
        $p = @{ Filter = 'Enabled -eq $true'; Properties = 'DNSHostName' }
        if ($SearchBase) { $p.SearchBase = $SearchBase }
        Get-ADComputer @p | ForEach-Object { if ($_.DNSHostName) { $cibles.Add($_.DNSHostName) } else { $cibles.Add($_.Name) } }
    }
    $exclus = @()
    if ($ExclureLecteurs) { $exclus = @($ExclureLecteurs | Where-Object { $_ } | ForEach-Object { $_.Trim().TrimEnd('\').ToUpperInvariant() }) }
}

process {
    if ($DepuisAD) { return }
    foreach ($o in $Ordinateurs) { if ($o -and -not $cibles.Contains($o)) { $cibles.Add($o) } }
}

end {
    # Windows PowerShell 5.1 lancé avec -File et une entrée standard redirigée
    # (outil de supervision...) : le bloc process peut ne jamais s'exécuter.
    if ($cibles.Count -eq 0 -and -not $DepuisAD) {
        foreach ($o in $Ordinateurs) { if ($o -and -not $cibles.Contains($o)) { $cibles.Add($o) } }
    }
    $resultats = New-Object System.Collections.Generic.List[object]
    $injoignables = New-Object System.Collections.Generic.List[object]

    foreach ($nom in $cibles) {
        $local = $nom -in @('.', 'localhost', $env:COMPUTERNAME)
        $session = $null
        try {
            $cim = @{ ErrorAction = 'Stop' }
            if (-not $local) {
                $opt = @{ ComputerName = $nom; OperationTimeoutSec = 20; ErrorAction = 'Stop' }
                if ($Identifiants) { $opt.Credential = $Identifiants }
                try { $session = New-CimSession @opt }
                catch { $session = New-CimSession @opt -SessionOption (New-CimSessionOption -Protocol Dcom) }
                $cim.CimSession = $session
            }
            $nomReel = (Get-CimInstance Win32_ComputerSystem @cim).Name
            foreach ($d in @(Get-CimInstance Win32_LogicalDisk -Filter 'DriveType=3' @cim)) {
                if ($exclus -contains $d.DeviceID.ToUpperInvariant()) { continue }
                if (-not $d.Size) { continue }
                $libreGo = [Math]::Round($d.FreeSpace / 1GB, 1)
                $pct = [Math]::Round(100 * $d.FreeSpace / $d.Size, 1)
                $statut = 'OK'
                if ($pct -lt $SeuilAttentionPct) { $statut = 'Attention' }
                if ($pct -lt $SeuilCritiquePct -or ($SeuilCritiqueGo -gt 0 -and $libreGo -lt $SeuilCritiqueGo)) { $statut = 'Critique' }
                $resultats.Add([PSCustomObject]@{
                    Ordinateur = $nomReel; Lecteur = $d.DeviceID; Nom = $d.VolumeName
                    Taille_Go = [Math]::Round($d.Size / 1GB, 1); Libre_Go = $libreGo; Libre_Pct = $pct; Statut = $statut
                })
                $niveau = switch ($statut) { 'OK' { 'INFO' } 'Attention' { 'ATTENTION' } default { 'ERREUR' } }
                Write-PKJournal -Niveau $niveau -Message "$nomReel $($d.DeviceID) : $($libreGo.ToString('0.0')) Go libres ($($pct.ToString('0.0')) %) - $statut"
            }
        }
        catch {
            $injoignables.Add([PSCustomObject]@{ Ordinateur = $nom; Erreur = ($_.Exception.Message -replace '\s+', ' ').Trim() })
            Write-PKJournal -Niveau ERREUR -Message "$nom : injoignable - $($_.Exception.Message)"
        }
        finally { if ($session) { Remove-CimSession $session -ErrorAction SilentlyContinue } }
    }

    # ---- Synthèse
    $nbCritique = @($resultats | Where-Object Statut -eq 'Critique').Count
    $nbAttention = @($resultats | Where-Object Statut -eq 'Attention').Count
    $pire = 'OK'
    if ($nbAttention) { $pire = 'Attention' }
    if ($nbCritique) { $pire = 'Critique' }
    $resume = "$nbCritique critique(s), $nbAttention attention, $($injoignables.Count) injoignable(s) sur $($cibles.Count) ordinateur(s)"

    # ---- Rapport HTML
    $couleurs = @{ 'OK' = '#2e7d32'; 'Attention' = '#ef6c00'; 'Critique' = '#c62828' }
    $lignes = foreach ($r in ($resultats | Sort-Object @{ e = { @{ 'Critique' = 0; 'Attention' = 1; 'OK' = 2 }[$_.Statut] } }, Libre_Pct)) {
        $barre = [Math]::Max(1, [Math]::Min(100, [int](100 - $r.Libre_Pct)))
        "<tr><td>$(ConvertTo-PKHtmlTexte $r.Ordinateur)</td><td>$($r.Lecteur)</td><td>$(ConvertTo-PKHtmlTexte $r.Nom)</td><td style='text-align:right'>$(([double]$r.Taille_Go).ToString('0.0'))</td><td style='text-align:right'>$(([double]$r.Libre_Go).ToString('0.0'))</td><td style='text-align:right'>$(([double]$r.Libre_Pct).ToString('0.0')) %</td><td><div style='background:#e4e7eb;width:120px;height:10px'><div style='background:$($couleurs[$r.Statut]);width:$([int]($barre * 1.2))px;height:10px'></div></div></td><td style='color:$($couleurs[$r.Statut]);font-weight:bold'>$($r.Statut)</td></tr>"
    }
    $html = "<!DOCTYPE html><html lang='fr'><head><meta charset='utf-8'><title>Espace disque</title></head><body style='font-family:Segoe UI,Arial,sans-serif;color:#1f2933'>"
    $html += "<h2 style='margin-bottom:4px'>Espace disque - <span style='color:$($couleurs[$pire])'>$pire</span></h2><p style='color:#52606d'>$resume - seuils : attention &lt; $SeuilAttentionPct %, critique &lt; $SeuilCritiquePct %$(if ($SeuilCritiqueGo) { " ou &lt; $SeuilCritiqueGo Go" })</p>"
    $html += "<table style='border-collapse:collapse;font-size:13px' cellpadding='5'><tr style='background:#1f4e79;color:#fff'><th>Ordinateur</th><th>Lecteur</th><th>Nom</th><th>Taille Go</th><th>Libre Go</th><th>Libre</th><th>Occupation</th><th>Statut</th></tr>$($lignes -join '')</table>"
    if ($injoignables.Count) {
        $html += "<h3 style='color:#c62828'>Injoignables</h3><ul>" + (($injoignables | ForEach-Object { "<li><b>$(ConvertTo-PKHtmlTexte $_.Ordinateur)</b> : $(ConvertTo-PKHtmlTexte $_.Erreur)</li>" }) -join '') + '</ul>'
    }
    $html += "<p style='color:#9aa5b1;font-size:11px'>PoshKit (poshkit.fr) - $(Get-Date -Format 'dd/MM/yyyy HH:mm')</p></body></html>"
    try {
        [void][System.IO.Directory]::CreateDirectory($DossierRapport)
        $fichier = Join-Path -Path $DossierRapport -ChildPath ('EspaceDisque_{0:yyyyMMdd_HHmmss}.html' -f $debut)
        [System.IO.File]::WriteAllText($fichier, $html, (New-Object System.Text.UTF8Encoding($false)))
        Write-PKJournal -Niveau INFO -Message "Rapport : $fichier"
    }
    catch { Write-PKJournal -Niveau ERREUR -Message "Rapport impossible à écrire : $($_.Exception.Message)" }

    # ---- Alerte e-mail
    if ($ServeurSmtp) {
        if ($pire -ne 'OK' -or $injoignables.Count -or $ToujoursEnvoyer) {
            $sujet = "[Disques] $pire - $resume"
            try {
                Send-PKMail -A $Destinataires -Sujet $sujet -CorpsHtml $html
                Write-PKJournal -Niveau OK -Message "Alerte envoyée à $($Destinataires -join ', ') : $sujet"
            }
            catch { Write-PKJournal -Niveau ERREUR -Message "Envoi de l'alerte impossible : $($_.Exception.InnerException.Message) $($_.Exception.Message)" }
        }
        else { Write-PKJournal -Niveau INFO -Message 'Tout est OK : aucun e-mail envoyé.' }
    }

    Write-PKJournal -Niveau INFO -Message "=== Fin : $pire - $resume ==="
    $resultats.ToArray()

    if ($CodeSortie) {
        $code = 0
        if ($pire -eq 'Attention') { $code = 1 }
        if ($pire -eq 'Critique') { $code = 2 }
        if ($injoignables.Count -and $code -lt 2) { $code = 3 }
        exit $code
    }
}
