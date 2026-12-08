<#
.SYNOPSIS
    Diagnostic d'un PC Windows avant achat (version 2).

.DESCRIPTION
    Contrôle l'identité de la machine, le matériel, les disques (SMART), la batterie,
    la stabilité et l'intégrité de l'historique, la sécurité (PC volé, géré à distance),
    puis lance un test de charge processeur. Produit un rapport HTML avec un verdict
    et un mode opératoire.

    Déterministe : durée de test fixe (nombre d'échantillons fixe), seuils fixes,
    ordre des contrôles fixe, aucun tirage aléatoire.
    Le script ne modifie rien sur la machine : il écrit uniquement le rapport.
    Lancez-le en administrateur, chargeur branché.
    Compatible Windows PowerShell 5.1 (Windows 10/11) et PowerShell 7.

    Code de sortie : 0 = OK, 1 = ATTENTION, 2 = PROBLEME, 3 = diagnostic incomplet.

.PARAMETER DureeCharge
    Durée du test de charge processeur en secondes (0 pour le désactiver). Défaut : 180.

.PARAMETER Smartctl
    Chemin de smartctl.exe (smartmontools). Par défaut : à côté du script, puis dans le PATH.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Diagnostic-PC.ps1

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Diagnostic-PC.ps1 -DureeCharge 300 -JoursHistorique 60
#>
[CmdletBinding()]
param(
    [string]$OutputDir = [Environment]::GetFolderPath('Desktop'),
    [ValidateRange(1, 365)][int]$JoursHistorique = 30,
    [ValidateRange(0, 1800)][int]$DureeCharge = 180,
    [string]$Smartctl = '',
    [switch]$NoOpen
)

Set-StrictMode -Version 2.0
$DossierScript = $PSScriptRoot

# --- Paramétrage (à ajuster ici, nulle part ailleurs) --------------------------------
$Seuils = @{
    RamMinGo                = 8
    DisqueUsureAttention    = 50     # % de durée de vie consommée (SMART)
    DisqueUsureProbleme     = 80
    DisqueHeuresAttention   = 20000  # heures sous tension
    DisqueTempAttention     = 60     # °C au repos
    EspaceLibreMinPct       = 10
    BatterieAttention       = 80     # % de la capacité d'origine
    BatterieProbleme        = 60
    BatterieCyclesAttention = 500
    CpuChargeAttention      = 80     # % au repos
    FiabiliteAttention      = 7      # indice de fiabilité Windows (sur 10)
    FiabiliteProbleme       = 5
    ChargeUtilisationMin    = 80     # % : en dessous, le test de charge n'est pas valable
    ChargePerfAttention     = 90     # % de la fréquence de base maintenue sous charge
    ChargePerfProbleme      = 70
    ChargeTempAttention     = 90     # °C (zone thermique ACPI)
    ChargeTempProbleme      = 95
}
$IntervalleCharge = 2  # secondes entre deux mesures du test de charge

# Événements du journal Système. ToutHistorique : recherche sur tout le journal.
$ControlesEvenements = @(
    @{ Nom = 'Écrans bleus (BSOD)';        Fournisseur = 'Microsoft-Windows-WER-SystemErrorReporting'; Ids = @(1001);           Attention = 1; Probleme = 3;   ToutHistorique = $false }
    @{ Nom = 'Arrêts brutaux';             Fournisseur = 'Microsoft-Windows-Kernel-Power';             Ids = @(41);             Attention = 1; Probleme = 5;   ToutHistorique = $false }
    @{ Nom = 'Erreurs matérielles (WHEA)'; Fournisseur = 'Microsoft-Windows-WHEA-Logger';              Ids = @();               Attention = 1; Probleme = 10;  ToutHistorique = $false }
    @{ Nom = 'Erreurs disque';             Fournisseur = 'disk';                                       Ids = @(7, 11, 51, 153); Attention = 1; Probleme = 1;   ToutHistorique = $false }
    @{ Nom = 'Journal système effacé';     Fournisseur = 'Microsoft-Windows-Eventlog';                 Ids = @(104);            Attention = 1; Probleme = 999; ToutHistorique = $true }
)

# Pages officielles de vérification de garantie (clé : expression régulière sur le fabricant).
$PagesGarantie = [ordered]@{
    '^Dell'          = 'https://www.dell.com/support/home/'
    'Lenovo'         = 'https://pcsupport.lenovo.com/warranty-lookup'
    '^(HP|Hewlett)'  = 'https://support.hp.com/fr-fr/check-warranty'
    'ASUS'           = 'https://www.asus.com/support/warranty-status-inquiry/'
}

# Logiciels de prise en main à distance ou de gestion de parc (recherche par nom).
$LogicielsDistance = @(
    'AnyDesk', 'TeamViewer', 'RustDesk', 'Splashtop', 'LogMeIn', 'ScreenConnect', 'ConnectWise',
    'RemotePC', 'Chrome Remote Desktop', 'Atera', 'NinjaRMM', 'NinjaOne', 'Kaseya', 'N-able',
    'GoTo Resolve', 'GoToAssist', 'Supremo', 'Ammyy', 'UltraVNC', 'TightVNC', 'RealVNC', 'Radmin',
    'Zoho Assist', 'DameWare', 'Action1', 'Parsec'
)

$ModeOperatoire = @(
    'Avant le rendez-vous : demander le numéro de série et le vérifier sur le site du fabricant (configuration d''origine, date d''achat, garantie restante).'
    'Sur place : brancher le chargeur, fermer les applications, lancer le script en administrateur (environ 5 minutes, test de charge inclus). Ne pas utiliser le PC pendant le test.'
    'Pendant le test de charge : écouter les ventilateurs (claquement, sifflement) et toucher le dessous du PC (point chaud localisé anormal).'
    'Faire les vérifications manuelles ci-dessous.'
    'Recommandé si le vendeur l''accepte (20 minutes et plus) : MemTest86 sur clé USB pour la mémoire, OCCT ou FurMark 10 minutes pour la carte graphique, HWiNFO pour les vraies températures du processeur, CrystalDiskInfo pour le SMART.'
    'Batterie : débrancher et utiliser 10 minutes. Une chute brutale (par ex. de 40 % à 5 %) révèle une batterie usée, même si le rapport la juge correcte.'
    'Après l''achat : réinitialiser Windows (Paramètres > Système > Récupération). Aucun nom d''organisation ne doit apparaître pendant l''installation. Désinstaller tout outil de prise en main à distance.'
)

$VerificationsManuelles = @(
    'Écran : afficher des fonds unis (blanc, noir, rouge, vert, bleu) pour repérer pixels morts et fuites de lumière'
    'Clavier et pavé tactile : tester toutes les touches (par ex. sur un site de test clavier)'
    'Ports USB, HDMI, jack, lecteur de carte : brancher un périphérique sur chacun'
    'Webcam, micro, haut-parleurs : ouvrir l''application Caméra et enregistrer un son'
    'Wi-Fi et Bluetooth : se connecter à un réseau et appairer un appareil'
    'Chargeur : vérifier qu''il charge bien le PC (chargeur d''origine ?)'
    'Châssis : charnières, coque, vis manquantes, traces de choc ou de liquide'
    'BIOS : entrer dans le BIOS au démarrage et vérifier qu''aucun mot de passe n''est demandé'
)

$CodeCharge = @'
using System;
using System.Diagnostics;
using System.Threading;
public static class DiagPcCharge {
    private static volatile bool arret;
    public static double Puits;
    public static Thread[] Demarrer(int nombre, int dureeMs) {
        arret = false;
        Thread[] t = new Thread[nombre];
        for (int i = 0; i < nombre; i++) {
            t[i] = new Thread(delegate() {
                Stopwatch sw = Stopwatch.StartNew();
                double x = 1.0;
                while (!arret && sw.ElapsedMilliseconds < dureeMs) {
                    for (int k = 1; k < 200000; k++) { x = Math.Sqrt(x * 1.0000001 + k); }
                }
                Puits = x;
            });
            t[i].IsBackground = true;
            t[i].Start();
        }
        return t;
    }
    public static void Arreter(Thread[] t, int delaiMs) {
        arret = true;
        foreach (Thread th in t) { th.Join(delaiMs); }
    }
}
'@

# --- Outils -------------------------------------------------------------------------------
$script:Resultats = New-Object System.Collections.Generic.List[object]

function Add-Resultat {
    param(
        [Parameter(Mandatory)][string]$Categorie,
        [Parameter(Mandatory)][string]$Controle,
        [Parameter(Mandatory)][ValidateSet('OK', 'ATTENTION', 'PROBLEME', 'INFO', 'NON TESTE')][string]$Statut,
        [string]$Detail = '',
        [string]$Lien = ''
    )
    $script:Resultats.Add([pscustomobject]@{
        Categorie = $Categorie; Controle = $Controle; Statut = $Statut; Detail = $Detail; Lien = $Lien
    })
}

# Exécute un contrôle ; une erreur n'arrête jamais le diagnostic.
function Invoke-Controle {
    param([string]$Categorie, [scriptblock]$Bloc)
    try { $null = & $Bloc }
    catch { Add-Resultat $Categorie 'Contrôle interrompu' 'NON TESTE' $_.Exception.Message }
}

# Valeur croissante = pire ; avec -Inverse, valeur décroissante = pire.
function Get-StatutSeuil {
    param([double]$Valeur, [double]$Attention, [double]$Probleme, [switch]$Inverse)
    if ($Inverse) {
        if ($Valeur -lt $Probleme) { return 'PROBLEME' }
        if ($Valeur -lt $Attention) { return 'ATTENTION' }
    }
    else {
        if ($Valeur -ge $Probleme) { return 'PROBLEME' }
        if ($Valeur -ge $Attention) { return 'ATTENTION' }
    }
    return 'OK'
}

# Lit une propriété imbriquée (« a.b.c ») ; $null si absente (compatible mode strict).
function Get-Prop {
    param($Objet, [string]$Chemin)
    $v = $Objet
    foreach ($nom in $Chemin.Split('.')) {
        if ($null -eq $v) { return $null }
        $p = $v.PSObject.Properties[$nom]
        if ($null -eq $p) { return $null }
        $v = $p.Value
    }
    return $v
}

function Get-Mediane {
    param([double[]]$Valeurs)
    $t = @($Valeurs | Sort-Object)
    $n = $t.Count
    if ($n -eq 0) { return $null }
    if ($n % 2 -eq 1) { return $t[[int](($n - 1) / 2)] }
    return ($t[[int]($n / 2) - 1] + $t[[int]($n / 2)]) / 2
}

function Test-EstAdmin {
    try {
        $id = [Security.Principal.WindowsIdentity]::GetCurrent()
        return (New-Object Security.Principal.WindowsPrincipal($id)).IsInRole(
            [Security.Principal.WindowsBuiltInRole]::Administrator)
    }
    catch { return $false }
}

function Write-NonTesteAdmin {
    param([string]$Categorie, [string]$Controle)
    Add-Resultat $Categorie $Controle 'NON TESTE' 'Relancer le script en administrateur'
}

# --- Système ------------------------------------------------------------------------------
function Test-Systeme {
    $cs = Get-CimInstance -ClassName Win32_ComputerSystem
    $bios = Get-CimInstance -ClassName Win32_BIOS
    $os = Get-CimInstance -ClassName Win32_OperatingSystem

    Add-Resultat 'Système' 'Modèle' 'INFO' ('{0} {1}' -f $cs.Manufacturer, $cs.Model)

    $serie = "$($bios.SerialNumber)".Trim()
    $seriesGeneriques = @('', '0', 'Default string', 'To be filled by O.E.M.', 'System Serial Number', 'None')
    if ($seriesGeneriques -contains $serie) {
        Add-Resultat 'Système' 'Numéro de série' 'ATTENTION' "« $serie » : numéro absent ou générique (carte mère remplacée ou PC assemblé ?)"
    }
    else {
        Add-Resultat 'Système' 'Numéro de série' 'INFO' "$serie (à comparer avec l'étiquette sous le PC et la facture)"
    }

    $page = $null
    foreach ($motif in $PagesGarantie.Keys) {
        if ("$($cs.Manufacturer)" -match $motif) { $page = $PagesGarantie[$motif]; break }
    }
    if ($page) {
        Add-Resultat 'Système' 'Garantie fabricant' 'INFO' "Saisir le n° $serie : vérifier configuration d'origine, date d'achat et garantie" -Lien $page
    }
    else {
        Add-Resultat 'Système' 'Garantie fabricant' 'INFO' "Saisir le n° $serie sur le site support de $($cs.Manufacturer)"
    }

    Add-Resultat 'Système' 'BIOS' 'INFO' ('{0} du {1:yyyy-MM-dd}' -f $bios.SMBIOSBIOSVersion, $bios.ReleaseDate)
    Add-Resultat 'Système' 'Windows' 'INFO' ('{0} (build {1})' -f $os.Caption, $os.BuildNumber)

    $age = [int][math]::Floor(((Get-Date) - $os.InstallDate).TotalDays)
    $detail = 'installé le {0:yyyy-MM-dd} (il y a {1} jours)' -f $os.InstallDate, $age
    if ($age -lt $JoursHistorique) { $detail += " : réinstallation récente, l'historique de stabilité est court" }
    Add-Resultat 'Système' 'Installation de Windows' 'INFO' $detail
}

function Test-Activation {
    $licences = @(Get-CimInstance -ClassName SoftwareLicensingProduct `
            -Filter "PartialProductKey IS NOT NULL AND ApplicationID='55c92734-d682-4d71-983e-d6ec3f16059f'")
    $actives = @($licences | Where-Object { $_.LicenseStatus -eq 1 })
    if ($actives.Count -gt 0) { Add-Resultat 'Système' 'Activation Windows' 'OK' "Activé : $($actives[0].Name)" }
    else { Add-Resultat 'Système' 'Activation Windows' 'ATTENTION' "Windows n'est pas activé" }

    $service = Get-CimInstance -ClassName SoftwareLicensingService
    if ("$($service.OA3xOriginalProductKey)".Trim()) {
        Add-Resultat 'Système' 'Licence d''origine' 'OK' 'Clé Windows intégrée au BIOS (licence constructeur)'
    }
    else {
        Add-Resultat 'Système' 'Licence d''origine' 'INFO' 'Aucune clé intégrée au BIOS : demander la preuve de licence'
    }
}

# --- Matériel ------------------------------------------------------------------------------
function Test-Processeur {
    foreach ($cpu in @(Get-CimInstance -ClassName Win32_Processor)) {
        Add-Resultat 'Processeur' 'Modèle' 'INFO' ('{0} : {1} cœurs / {2} threads, {3} MHz max' -f `
                "$($cpu.Name)".Trim(), $cpu.NumberOfCores, $cpu.NumberOfLogicalProcessors, $cpu.MaxClockSpeed)
        if ($null -ne $cpu.LoadPercentage) {
            $statut = Get-StatutSeuil $cpu.LoadPercentage $Seuils.CpuChargeAttention 101
            $detail = "$($cpu.LoadPercentage) %"
            if ($statut -ne 'OK') { $detail += ' au repos : vérifier les processus en arrière-plan' }
            Add-Resultat 'Processeur' 'Charge au repos' $statut $detail
        }
    }
}

function Test-Memoire {
    $barrettes = @(Get-CimInstance -ClassName Win32_PhysicalMemory)
    $totalGo = [math]::Round((($barrettes | Measure-Object -Property Capacity -Sum).Sum) / 1GB, 1)
    $emplacements = (@(Get-CimInstance -ClassName Win32_PhysicalMemoryArray) |
            Measure-Object -Property MemoryDevices -Sum).Sum
    $statut = if ($totalGo -lt $Seuils.RamMinGo) { 'ATTENTION' } else { 'OK' }
    Add-Resultat 'Mémoire' 'Quantité' $statut ('{0} Go sur {1} barrette(s), {2} emplacement(s) au total' -f `
            $totalGo, $barrettes.Count, $emplacements)
    foreach ($b in $barrettes) {
        Add-Resultat 'Mémoire' "Barrette $($b.DeviceLocator)" 'INFO' ('{0} Go, {1} MHz, {2} {3}' -f `
                [math]::Round($b.Capacity / 1GB), $b.Speed, "$($b.Manufacturer)".Trim(), "$($b.PartNumber)".Trim())
    }
}

function Test-Disques {
    param([bool]$EstAdmin)
    foreach ($d in @(Get-PhysicalDisk)) {
        $nom = '{0} ({1}, {2}, {3} Go)' -f $d.FriendlyName, $d.MediaType, $d.BusType, [math]::Round($d.Size / 1GB)
        $sain = @('Healthy', '0') -contains "$($d.HealthStatus)"
        $statut = if ($sain) { 'OK' } else { 'PROBLEME' }
        Add-Resultat 'Disques' $nom $statut ('Santé : {0}, état : {1}' -f $d.HealthStatus, (@($d.OperationalStatus) -join ', '))

        $prefixe = "$($d.FriendlyName) :"
        if (-not $EstAdmin) { Write-NonTesteAdmin 'Disques' "$prefixe compteurs Windows"; continue }

        $c = Get-StorageReliabilityCounter -PhysicalDisk $d
        if ($null -eq $c) {
            Add-Resultat 'Disques' "$prefixe compteurs Windows" 'NON TESTE' 'Compteurs non exposés par ce disque ou son pilote'
            continue
        }
        if ($null -ne $c.Wear) {
            Add-Resultat 'Disques' "$prefixe usure" `
            (Get-StatutSeuil $c.Wear $Seuils.DisqueUsureAttention $Seuils.DisqueUsureProbleme) "$($c.Wear) % de la durée de vie consommée"
        }
        if ($null -ne $c.PowerOnHours) {
            Add-Resultat 'Disques' "$prefixe heures d'utilisation" `
            (Get-StatutSeuil $c.PowerOnHours $Seuils.DisqueHeuresAttention ([double]::MaxValue)) `
            ('{0} h (≈ {1} jours sous tension)' -f $c.PowerOnHours, [math]::Round($c.PowerOnHours / 24))
        }
        if ($null -ne $c.Temperature -and $c.Temperature -gt 0) {
            Add-Resultat 'Disques' "$prefixe température" `
            (Get-StatutSeuil $c.Temperature $Seuils.DisqueTempAttention ([double]::MaxValue)) "$($c.Temperature) °C"
        }
        if ($null -ne $c.ReadErrorsUncorrected) {
            $s = if ($c.ReadErrorsUncorrected -gt 0) { 'PROBLEME' } else { 'OK' }
            Add-Resultat 'Disques' "$prefixe erreurs de lecture non corrigées" $s "$($c.ReadErrorsUncorrected)"
        }
    }

    $sys = Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DeviceID='$env:SystemDrive'"
    if ($sys -and $sys.Size -gt 0) {
        $pct = [math]::Round(100 * $sys.FreeSpace / $sys.Size)
        $s = if ($pct -lt $Seuils.EspaceLibreMinPct) { 'ATTENTION' } else { 'OK' }
        Add-Resultat 'Disques' "Espace libre sur $env:SystemDrive" $s ('{0} % ({1} Go sur {2} Go)' -f `
                $pct, [math]::Round($sys.FreeSpace / 1GB), [math]::Round($sys.Size / 1GB))
    }
}

function Find-Smartctl {
    param([string]$Chemin)
    if ($Chemin) {
        if (Test-Path -LiteralPath $Chemin) { return (Resolve-Path -LiteralPath $Chemin).Path }
        throw "smartctl introuvable : $Chemin"
    }
    if ($DossierScript) {
        $local = Join-Path $DossierScript 'smartctl.exe'
        if (Test-Path -LiteralPath $local) { return $local }
    }
    $cmd = Get-Command -Name smartctl -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($cmd) { return $cmd.Path }
    return $null
}

function Invoke-SmartctlJson {
    param([string]$Exe, [string[]]$Arguments)
    $brut = (& $Exe @Arguments 2>$null) -join "`n"
    if (-not $brut.Trim()) { throw "smartctl n'a rien renvoyé ($($Arguments -join ' '))" }
    return ConvertFrom-Json $brut
}

function Test-SmartctlDisque {
    param([string]$Exe, [string]$Nom, [string]$Type)
    $info = Invoke-SmartctlJson -Exe $Exe -Arguments @('-a', '-j', '-d', $Type, $Nom)
    $modele = Get-Prop $info 'model_name'
    if (-not $modele) { $modele = $Nom }
    $p = "$modele [smartctl] :"
    $avant = $script:Resultats.Count

    $code = Get-Prop $info 'smartctl.exit_status'
    if ($null -ne $code -and ([int]$code -band 3)) {
        $msg = Get-Prop (@(Get-Prop $info 'smartctl.messages') | Select-Object -First 1) 'string'
        Add-Resultat 'Disques' "$p lecture" 'NON TESTE' "smartctl n'a pas pu lire le disque : $msg"
        return
    }

    $passe = Get-Prop $info 'smart_status.passed'
    if ($null -ne $passe) {
        $s = if ($passe) { 'OK' } else { 'PROBLEME' }
        $d = if ($passe) { 'Réussi' } else { 'ÉCHEC : le disque se déclare défaillant' }
        Add-Resultat 'Disques' "$p statut SMART global" $s $d
    }

    $nvme = Get-Prop $info 'nvme_smart_health_information_log'
    if ($null -ne $nvme) {
        $cw = Get-Prop $nvme 'critical_warning'
        if ($null -ne $cw) {
            $s = if ([int]$cw -gt 0) { 'PROBLEME' } else { 'OK' }
            Add-Resultat 'Disques' "$p avertissement critique" $s "Code $cw"
        }
        $usure = Get-Prop $nvme 'percentage_used'
        if ($null -ne $usure) {
            Add-Resultat 'Disques' "$p usure" (Get-StatutSeuil $usure $Seuils.DisqueUsureAttention $Seuils.DisqueUsureProbleme) "$usure % de la durée de vie consommée"
        }
        $erreurs = Get-Prop $nvme 'media_errors'
        if ($null -ne $erreurs) {
            $s = if ([double]$erreurs -gt 0) { 'PROBLEME' } else { 'OK' }
            Add-Resultat 'Disques' "$p erreurs de support" $s "$erreurs"
        }
        $ecrits = Get-Prop $nvme 'data_units_written'
        if ($null -ne $ecrits) {
            Add-Resultat 'Disques' "$p volume écrit" 'INFO' ('{0:N1} To écrits depuis la fabrication' -f ([double]$ecrits * 512000 / 1e12))
        }
    }

    $table = Get-Prop $info 'ata_smart_attributes.table'
    if ($null -ne $table) {
        $attributs = @(
            @{ Id = 5;   Nom = 'secteurs réalloués';           Statut = 'ATTENTION' }
            @{ Id = 197; Nom = 'secteurs en attente';          Statut = 'PROBLEME' }
            @{ Id = 198; Nom = 'secteurs illisibles hors ligne'; Statut = 'PROBLEME' }
        )
        foreach ($a in $attributs) {
            $ligne = @($table) | Where-Object { [int](Get-Prop $_ 'id') -eq $a.Id } | Select-Object -First 1
            if ($null -eq $ligne) { continue }
            $brut = [double](Get-Prop $ligne 'raw.value')
            $s = if ($brut -gt 0) { $a.Statut } else { 'OK' }
            Add-Resultat 'Disques' "$p $($a.Nom)" $s "$brut"
        }
    }

    $heures = Get-Prop $info 'power_on_time.hours'
    if ($null -ne $heures) {
        Add-Resultat 'Disques' "$p heures d'utilisation" `
        (Get-StatutSeuil $heures $Seuils.DisqueHeuresAttention ([double]::MaxValue)) "$heures h"
    }

    if ($script:Resultats.Count -eq $avant) {
        Add-Resultat 'Disques' "$p données SMART" 'NON TESTE' 'Aucune donnée SMART exploitable (disque USB ou contrôleur non supporté ?)'
    }
}

function Test-Smartctl {
    param([string]$Exe, [bool]$EstAdmin)
    if (-not $Exe) {
        Add-Resultat 'Disques' 'smartctl' 'INFO' 'Absent : placer smartctl.exe (smartmontools) à côté du script pour un SMART complet'
        return
    }
    if (-not $EstAdmin) { Write-NonTesteAdmin 'Disques' 'smartctl'; return }
    $scan = Invoke-SmartctlJson -Exe $Exe -Arguments @('--scan', '-j')
    $disques = Get-Prop $scan 'devices'
    if ($null -eq $disques) {
        Add-Resultat 'Disques' 'smartctl' 'NON TESTE' 'smartctl ne détecte aucun disque'
        return
    }
    foreach ($dev in @($disques)) {
        $nom = "$(Get-Prop $dev 'name')"; $type = "$(Get-Prop $dev 'type')"
        Invoke-Controle 'Disques' { Test-SmartctlDisque -Exe $Exe -Nom $nom -Type $type }
    }
}

function Test-Batterie {
    if (@(Get-CimInstance -ClassName Win32_Battery).Count -eq 0) {
        Add-Resultat 'Batterie' 'Présence' 'INFO' 'Aucune batterie détectée (PC fixe ?)'
        return
    }
    $xmlPath = Join-Path ([IO.Path]::GetTempPath()) ("diag-pc-batterie-$PID.xml")
    try {
        $null = & powercfg /batteryreport /xml /output $xmlPath 2>&1
        if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $xmlPath)) {
            throw "powercfg /batteryreport a échoué (code $LASTEXITCODE)"
        }
        [xml]$rapport = Get-Content -LiteralPath $xmlPath -Raw
        $i = 0
        foreach ($b in @($rapport.BatteryReport.Batteries.Battery)) {
            $i++
            $design = [double]$b.DesignCapacity
            $pleine = [double]$b.FullChargeCapacity
            if ($design -le 0) {
                Add-Resultat 'Batterie' "Batterie $i : santé" 'NON TESTE' "Capacité d'origine non communiquée par la batterie"
                continue
            }
            $sante = [math]::Round(100 * $pleine / $design)
            Add-Resultat 'Batterie' "Batterie $i : santé" `
            (Get-StatutSeuil $sante $Seuils.BatterieAttention $Seuils.BatterieProbleme -Inverse) `
            ("{0} % de la capacité d'origine ({1} / {2} mWh)" -f $sante, $pleine, $design)

            $cycles = [int]$b.CycleCount
            if ($cycles -gt 0) {
                Add-Resultat 'Batterie' "Batterie $i : cycles" `
                (Get-StatutSeuil $cycles $Seuils.BatterieCyclesAttention ([double]::MaxValue)) "$cycles cycles de charge"
            }
            else {
                Add-Resultat 'Batterie' "Batterie $i : cycles" 'INFO' 'Nombre de cycles non communiqué'
            }
        }
        if ($i -eq 0) { Add-Resultat 'Batterie' 'Santé' 'NON TESTE' 'Batterie présente mais absente du rapport powercfg' }
    }
    finally {
        Remove-Item -LiteralPath $xmlPath -ErrorAction SilentlyContinue
    }
}

function Test-Graphique {
    foreach ($g in @(Get-CimInstance -ClassName Win32_VideoController)) {
        $s = if ($g.ConfigManagerErrorCode -eq 0) { 'OK' } else { 'PROBLEME' }
        Add-Resultat 'Graphique' $g.Name $s ('Pilote {0}, code périphérique {1}' -f $g.DriverVersion, $g.ConfigManagerErrorCode)
    }
}

# --- Stabilité et intégrité de l'historique --------------------------------------------------
function Get-NombreEvenements {
    param([string]$Fournisseur, [int[]]$Ids, [int]$Jours)
    $filtre = @{ LogName = 'System'; ProviderName = $Fournisseur }
    if ($Jours -gt 0) { $filtre['StartTime'] = (Get-Date).AddDays(-$Jours) }
    if ($Ids -and $Ids.Count -gt 0) { $filtre['Id'] = $Ids }
    try {
        return @(Get-WinEvent -FilterHashtable $filtre -ErrorAction Stop).Count
    }
    catch {
        # « Aucun événement » ou « fournisseur absent » = 0 ; toute autre erreur remonte.
        if ($_.FullyQualifiedErrorId -match '^NoMatching(Events|Providers)Found') { return 0 }
        throw
    }
}

function Test-Historique {
    $plusAncien = (Get-WinEvent -LogName System -MaxEvents 1 -Oldest).TimeCreated
    $jours = [int][math]::Floor(((Get-Date) - $plusAncien).TotalDays)
    if ($jours -lt $JoursHistorique) {
        Add-Resultat 'Stabilité' 'Profondeur du journal' 'ATTENTION' "Le journal ne couvre que $jours jour(s) : historique insuffisant pour juger la stabilité"
    }
    else {
        Add-Resultat 'Stabilité' 'Profondeur du journal' 'OK' ("$jours jours d'historique (depuis le {0:yyyy-MM-dd})" -f $plusAncien)
    }
}

function Test-Stabilite {
    param([int]$Jours)
    Invoke-Controle 'Stabilité' { Test-Historique }
    foreach ($ctl in $ControlesEvenements) {
        Invoke-Controle 'Stabilité' {
            $periode = if ($ctl['ToutHistorique']) { 0 } else { $Jours }
            $n = Get-NombreEvenements -Fournisseur $ctl['Fournisseur'] -Ids $ctl['Ids'] -Jours $periode
            $texte = if ($periode -eq 0) { "$n sur tout l'historique" } else { "$n sur les $Jours derniers jours" }
            Add-Resultat 'Stabilité' $ctl['Nom'] (Get-StatutSeuil $n $ctl['Attention'] $ctl['Probleme']) $texte
        }
    }
    Invoke-Controle 'Stabilité' {
        $mesures = @(Get-CimInstance -ClassName Win32_ReliabilityStabilityMetrics | Sort-Object -Property TimeGenerated -Descending)
        if ($mesures.Count -eq 0) {
            Add-Resultat 'Stabilité' 'Indice de fiabilité Windows' 'INFO' 'Indisponible (collecte désactivée sur ce PC)'
        }
        else {
            $indice = [math]::Round([double]$mesures[0].SystemStabilityIndex, 1)
            Add-Resultat 'Stabilité' 'Indice de fiabilité Windows' `
            (Get-StatutSeuil $indice $Seuils.FiabiliteAttention $Seuils.FiabiliteProbleme -Inverse) "$indice / 10 (détail : perfmon /rel)"
        }
    }
}

# --- Sécurité : PC volé, géré ou contrôlé à distance ---------------------------------------------
function Get-InscriptionsMdm {
    $base = 'HKLM:\SOFTWARE\Microsoft\Enrollments'
    if (-not (Test-Path -LiteralPath $base)) { return @() }
    return @(Get-ChildItem -LiteralPath $base -ErrorAction SilentlyContinue |
            ForEach-Object { Get-ItemProperty -LiteralPath $_.PSPath -ErrorAction SilentlyContinue } |
            Where-Object { (Get-Prop $_ 'ProviderID') -eq 'MS DM Server' } |
            ForEach-Object { "$(Get-Prop $_ 'UPN')" })
}

function Test-Rattachement {
    $cs = Get-CimInstance -ClassName Win32_ComputerSystem
    if ($cs.PartOfDomain) {
        Add-Resultat 'Sécurité' 'Domaine d''entreprise' 'ATTENTION' "Membre du domaine « $($cs.Domain) » : PC d'entreprise, exiger une preuve de sortie de parc"
    }
    else {
        Add-Resultat 'Sécurité' 'Domaine d''entreprise' 'OK' 'Aucun domaine'
    }

    $sortie = @(& dsregcmd /status 2>$null)
    $lignes = @($sortie | Where-Object { $_ -match '^\s*(AzureAdJoined|EnterpriseJoined)\s*:\s*YES' })
    if ($lignes.Count -gt 0) {
        Add-Resultat 'Sécurité' 'Annuaire d''organisation (Entra ID)' 'ATTENTION' `
            'PC inscrit dans l''annuaire d''une organisation : il peut être bloqué ou effacé à distance'
    }
    elseif ($sortie.Count -gt 0) {
        Add-Resultat 'Sécurité' 'Annuaire d''organisation (Entra ID)' 'OK' 'Non inscrit'
    }
    else {
        Add-Resultat 'Sécurité' 'Annuaire d''organisation (Entra ID)' 'NON TESTE' 'dsregcmd indisponible'
    }

    $mdm = @(Get-InscriptionsMdm)
    if ($mdm.Count -gt 0) {
        Add-Resultat 'Sécurité' 'Gestion à distance (MDM)' 'ATTENTION' `
            "Inscrit dans une gestion de parc (Intune ou équivalent) : $(($mdm | Where-Object { $_ }) -join ', ')"
    }
    else {
        Add-Resultat 'Sécurité' 'Gestion à distance (MDM)' 'OK' 'Aucune inscription'
    }
}

function Get-LogicielsInstalles {
    $chemins = @(
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'
        'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
    )
    $noms = foreach ($c in $chemins) {
        foreach ($e in @(Get-ItemProperty -Path $c -ErrorAction SilentlyContinue)) {
            $n = Get-Prop $e 'DisplayName'
            if ($n) { "$n" }
        }
    }
    return @($noms | Sort-Object -Unique)
}

function Test-PriseEnMain {
    $services = @(Get-CimInstance -ClassName Win32_Service | ForEach-Object { "$($_.Name) $($_.DisplayName)" })
    $sources = @(Get-LogicielsInstalles) + $services
    $trouves = @(foreach ($m in $LogicielsDistance) {
            if (@($sources | Where-Object { $_ -like "*$m*" }).Count -gt 0) { $m }
        })
    if ($trouves.Count -eq 0) {
        Add-Resultat 'Sécurité' 'Prise en main à distance' 'OK' 'Aucun logiciel connu détecté'
        return
    }
    foreach ($m in $trouves) {
        Add-Resultat 'Sécurité' "Prise en main à distance : $m" 'ATTENTION' `
            'Installé ou service présent : quelqu''un peut garder la main sur le PC. Désinstaller après l''achat'
    }
}

function Test-SecuriteAdmin {
    param([bool]$EstAdmin)
    if (-not $EstAdmin) {
        foreach ($c in 'TPM', 'Secure Boot', 'BitLocker') { Write-NonTesteAdmin 'Sécurité' $c }
        return
    }

    Invoke-Controle 'Sécurité' {
        $tpm = Get-CimInstance -Namespace 'root/cimv2/security/microsofttpm' -ClassName Win32_Tpm
        if ($null -eq $tpm) {
            Add-Resultat 'Sécurité' 'TPM' 'ATTENTION' 'Aucun TPM actif : Windows 11 impossible sans réglage BIOS'
        }
        else {
            $version = ("$($tpm.SpecVersion)" -split ',')[0].Trim()
            $s = if ($version -like '2*') { 'OK' } else { 'ATTENTION' }
            Add-Resultat 'Sécurité' 'TPM' $s "Version $version (2.0 requis pour Windows 11)"
        }
    }

    Invoke-Controle 'Sécurité' {
        try {
            $actif = Confirm-SecureBootUEFI
            $s = if ($actif) { 'OK' } else { 'ATTENTION' }
            $d = if ($actif) { 'Activé' } else { 'Désactivé dans le BIOS' }
            Add-Resultat 'Sécurité' 'Secure Boot' $s $d
        }
        catch [System.PlatformNotSupportedException] {
            Add-Resultat 'Sécurité' 'Secure Boot' 'ATTENTION' 'BIOS en mode Legacy (pas UEFI)'
        }
    }

    Invoke-Controle 'Sécurité' {
        $vol = Get-CimInstance -Namespace 'root/cimv2/security/microsoftvolumeencryption' `
            -ClassName Win32_EncryptableVolume -Filter "DriveLetter='$env:SystemDrive'"
        if ($null -eq $vol -or $vol.ProtectionStatus -eq 0) {
            Add-Resultat 'Sécurité' 'BitLocker' 'OK' 'Disque système non chiffré'
        }
        elseif ($vol.ProtectionStatus -eq 1) {
            Add-Resultat 'Sécurité' 'BitLocker' 'ATTENTION' `
                'Disque chiffré : exiger que le vendeur désactive BitLocker ou remette la clé de récupération'
        }
        else {
            Add-Resultat 'Sécurité' 'BitLocker' 'INFO' "État de protection inconnu ($($vol.ProtectionStatus))"
        }
    }
}

function Test-Peripheriques {
    $enErreur = @(Get-CimInstance -ClassName Win32_PnPEntity -Filter 'ConfigManagerErrorCode <> 0')
    if ($enErreur.Count -eq 0) {
        Add-Resultat 'Périphériques' 'Gestionnaire de périphériques' 'OK' 'Aucun périphérique en erreur'
        return
    }
    foreach ($p in $enErreur) {
        $nom = if ($p.Name) { $p.Name } else { $p.DeviceID }
        $s = if ($p.ConfigManagerErrorCode -eq 22) { 'INFO' } else { 'ATTENTION' }
        $d = switch ($p.ConfigManagerErrorCode) {
            22 { 'Désactivé' }
            28 { 'Pilote absent' }
            default { "Code d'erreur $($p.ConfigManagerErrorCode)" }
        }
        Add-Resultat 'Périphériques' $nom $s $d
    }
}

function Test-Reseau {
    $cartes = @(Get-CimInstance -ClassName Win32_NetworkAdapter -Filter 'PhysicalAdapter = TRUE')
    $wifi = @($cartes | Where-Object { "$($_.Name)" -match 'Wi-?Fi|Wireless|WLAN|802\.11' })
    foreach ($c in $cartes) { Add-Resultat 'Réseau' 'Carte' 'INFO' $c.Name }
    if ($wifi.Count -eq 0) { Add-Resultat 'Réseau' 'Wi-Fi' 'ATTENTION' 'Aucune carte Wi-Fi détectée' }
    else { Add-Resultat 'Réseau' 'Wi-Fi' 'OK' 'Carte Wi-Fi présente' }
}

# --- Test de charge processeur ---------------------------------------------------------------------
function Start-ChargeCpu {
    param([int]$Threads, [int]$DureeMs)
    if (-not ('DiagPcCharge' -as [type])) { Add-Type -TypeDefinition $CodeCharge -Language CSharp }
    return , ([DiagPcCharge]::Demarrer($Threads, $DureeMs))
}

function Stop-ChargeCpu {
    param($Threads)
    if ($null -ne $Threads) { [DiagPcCharge]::Arreter($Threads, 5000) }
}

function Wait-Intervalle { param([int]$Secondes) Start-Sleep -Seconds $Secondes }

function Get-EchantillonCharge {
    $p = Get-CimInstance -ClassName Win32_PerfFormattedData_Counters_ProcessorInformation -Filter "Name='_Total'"
    $temp = $null
    try {
        $zones = @(Get-CimInstance -ClassName Win32_PerfFormattedData_Counters_ThermalZoneInformation)
        $kelvins = @($zones | ForEach-Object { [double](Get-Prop $_ 'Temperature') } | Where-Object { $_ -gt 0 })
        if ($kelvins.Count -gt 0) { $temp = [math]::Round(($kelvins | Measure-Object -Maximum).Maximum - 273.15, 1) }
    }
    catch { $temp = $null }
    $perf = Get-Prop $p 'PercentProcessorPerformance'
    $util = Get-Prop $p 'PercentProcessorTime'
    return [pscustomobject]@{
        Perf    = $(if ($null -ne $perf) { [double]$perf } else { $null })
        Utilite = $(if ($null -ne $util) { [double]$util } else { $null })
        TempC   = $temp
    }
}

# Analyse pure (sans effet de bord) d'une série d'échantillons.
function Get-AnalyseCharge {
    param([object[]]$Echantillons)
    $n = $Echantillons.Count
    $perf = @($Echantillons | ForEach-Object { [double]$_.Perf })
    $quart = [math]::Max(1, [int][math]::Floor($n / 4))
    $moitie = [math]::Max(1, [int][math]::Floor($n / 2))
    $temps = @($Echantillons | Where-Object { $null -ne $_.TempC } | ForEach-Object { [double]$_.TempC })
    $mesureTemp = if ($temps.Count -gt 0) { $temps | Measure-Object -Minimum -Maximum } else { $null }
    return [pscustomobject]@{
        Debut       = Get-Mediane $perf[0..($quart - 1)]
        Fin         = Get-Mediane $perf[($n - $moitie)..($n - 1)]
        Utilisation = [math]::Round(($Echantillons | Measure-Object -Property Utilite -Average).Average)
        TempMin     = $(if ($mesureTemp) { $mesureTemp.Minimum } else { $null })
        TempMax     = $(if ($mesureTemp) { $mesureTemp.Maximum } else { $null })
    }
}

function Test-SurSecteur {
    $batteries = @(Get-CimInstance -ClassName Win32_Battery)
    if ($batteries.Count -eq 0) { return $true }
    # BatteryStatus 1, 4, 5 : sur batterie (décharge, faible, critique).
    return (@($batteries | Where-Object { @(1, 4, 5) -contains [int]$_.BatteryStatus }).Count -eq 0)
}

function Test-Charge {
    param([int]$DureeSecondes)
    $cat = 'Test de charge'
    if ($DureeSecondes -le 0) { Add-Resultat $cat 'Processeur' 'INFO' 'Désactivé (-DureeCharge 0)'; return }
    if (-not (Test-SurSecteur)) {
        Add-Resultat $cat 'Processeur' 'NON TESTE' 'PC sur batterie : brancher le chargeur et relancer (sinon le bridage est normal)'
        return
    }
    $n = [math]::Max(3, [int][math]::Floor($DureeSecondes / $IntervalleCharge))
    Write-Host ('Test de charge processeur : {0} s, ne pas utiliser le PC...' -f ($n * $IntervalleCharge))

    $null = Get-EchantillonCharge   # amorce les compteurs de performance
    $threads = Start-ChargeCpu -Threads ([Environment]::ProcessorCount) -DureeMs (($n + 2) * $IntervalleCharge * 1000)
    $ech = New-Object System.Collections.Generic.List[object]
    try {
        for ($i = 0; $i -lt $n; $i++) {
            Wait-Intervalle -Secondes $IntervalleCharge
            $ech.Add((Get-EchantillonCharge))
        }
    }
    finally { Stop-ChargeCpu -Threads $threads }

    if (@($ech | Where-Object { $null -eq $_.Perf -or $null -eq $_.Utilite }).Count -gt 0) {
        Add-Resultat $cat 'Processeur' 'NON TESTE' 'Compteurs de performance Windows indisponibles'
        return
    }
    $a = Get-AnalyseCharge -Echantillons $ech.ToArray()
    if ($a.Utilisation -lt $Seuils.ChargeUtilisationMin) {
        Add-Resultat $cat 'Processeur' 'NON TESTE' "Charge insuffisante ($($a.Utilisation) %) : fermer les applications et relancer"
        return
    }
    $detail = 'Fréquence maintenue : {0} % de la fréquence de base en fin de test (début : {1} %), charge {2} %, {3} s' -f `
        [math]::Round($a.Fin), [math]::Round($a.Debut), $a.Utilisation, ($n * $IntervalleCharge)
    $s = Get-StatutSeuil $a.Fin $Seuils.ChargePerfAttention $Seuils.ChargePerfProbleme -Inverse
    if ($s -ne 'OK') { $detail += ' : bridage (refroidissement encrassé, pâte thermique, alimentation)' }
    Add-Resultat $cat 'Processeur' $s $detail

    if ($null -eq $a.TempMax) {
        Add-Resultat $cat 'Température' 'INFO' 'Non exposée par Windows : la contrôler avec HWiNFO pendant un test'
    }
    elseif (($a.TempMax - $a.TempMin) -lt 1) {
        Add-Resultat $cat 'Température' 'INFO' "Capteur ACPI figé à $($a.TempMax) °C : non significatif, utiliser HWiNFO"
    }
    else {
        Add-Resultat $cat 'Température' (Get-StatutSeuil $a.TempMax $Seuils.ChargeTempAttention $Seuils.ChargeTempProbleme) `
            "Maximum $($a.TempMax) °C (zone thermique ACPI, indicatif)"
    }
}

# --- Verdict et rapport --------------------------------------------------------------------------
function Get-Verdict {
    param([object[]]$Resultats)
    $nb = @{}
    foreach ($s in 'PROBLEME', 'ATTENTION', 'NON TESTE') {
        $nb[$s] = @($Resultats | Where-Object { $_.Statut -eq $s }).Count
    }
    if ($nb['PROBLEME'] -gt 0) {
        $statut = 'PROBLEME'; $msg = "$($nb['PROBLEME']) défaut(s) détecté(s) : négocier le prix ou renoncer"
    }
    elseif ($nb['ATTENTION'] -gt 0) {
        $statut = 'ATTENTION'; $msg = "$($nb['ATTENTION']) point(s) à éclaircir avec le vendeur"
    }
    elseif (@($Resultats | Where-Object { $_.Controle -eq 'Contrôle interrompu' }).Count -gt 0) {
        # Un contrôle en échec ne doit jamais aboutir à un faux « OK ».
        $statut = 'NON TESTE'; $msg = 'Diagnostic incomplet : des contrôles ont échoué, impossible de conclure'
    }
    else {
        $statut = 'OK'; $msg = 'Aucun défaut détecté par les contrôles automatiques'
    }
    if ($nb['NON TESTE'] -gt 0) { $msg += " ($($nb['NON TESTE']) contrôle(s) non effectué(s))" }
    $codes = @{ 'OK' = 0; 'ATTENTION' = 1; 'PROBLEME' = 2; 'NON TESTE' = 3 }
    return [pscustomobject]@{ Statut = $statut; Message = $msg; Code = $codes[$statut] }
}

function ConvertTo-HtmlSecurise { param([string]$Texte) [System.Net.WebUtility]::HtmlEncode($Texte) }

function Export-RapportHtml {
    param([object[]]$Resultats, [object]$Verdict, [bool]$EstAdmin, [string]$Chemin, [string]$Parametres)
    $couleurs = @{ 'OK' = '#1a7f37'; 'ATTENTION' = '#b35900'; 'PROBLEME' = '#c62828'; 'INFO' = '#555'; 'NON TESTE' = '#777' }
    $sb = New-Object System.Text.StringBuilder
    $null = $sb.Append(@"
<!DOCTYPE html><html lang="fr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Diagnostic PC</title><style>
body{font-family:Segoe UI,Arial,sans-serif;max-width:960px;margin:24px auto;padding:0 16px;color:#222}
h1{margin-bottom:4px}.meta{color:#666;margin-top:0}
.verdict{padding:14px 18px;border-radius:8px;color:#fff;font-size:1.15em;margin:16px 0}
table{border-collapse:collapse;width:100%;margin-bottom:24px}th,td{text-align:left;padding:6px 8px;border-bottom:1px solid #e3e3e3;vertical-align:top}
th{background:#f4f4f4}td.s{font-weight:600;white-space:nowrap}h2{margin-top:28px}li{margin:6px 0}
</style></head><body>
"@)
    $null = $sb.AppendFormat('<h1>Diagnostic PC avant achat</h1><p class="meta">{0} — {1:dd/MM/yyyy HH:mm} — {2} — {3}</p>',
        (ConvertTo-HtmlSecurise $env:COMPUTERNAME), (Get-Date),
        $(if ($EstAdmin) { 'exécuté en administrateur' } else { 'exécuté sans droits administrateur : contrôles partiels' }),
        (ConvertTo-HtmlSecurise $Parametres))
    $null = $sb.AppendFormat('<div class="verdict" style="background:{0}">{1} — {2}</div>',
        $couleurs[$Verdict.Statut], $Verdict.Statut, (ConvertTo-HtmlSecurise $Verdict.Message))

    foreach ($groupe in ($Resultats | Group-Object -Property Categorie)) {
        $null = $sb.AppendFormat('<h2>{0}</h2><table><tr><th>Contrôle</th><th>Statut</th><th>Détail</th></tr>',
            (ConvertTo-HtmlSecurise $groupe.Name))
        foreach ($r in $groupe.Group) {
            $lien = ''
            if ($r.Lien) { $lien = ' — <a href="{0}">{0}</a>' -f (ConvertTo-HtmlSecurise $r.Lien) }
            $null = $sb.AppendFormat('<tr><td>{0}</td><td class="s" style="color:{1}">{2}</td><td>{3}{4}</td></tr>',
                (ConvertTo-HtmlSecurise $r.Controle), $couleurs[$r.Statut], $r.Statut, (ConvertTo-HtmlSecurise $r.Detail), $lien)
        }
        $null = $sb.Append('</table>')
    }

    $null = $sb.Append('<h2>Mode opératoire</h2><ol>')
    foreach ($e in $ModeOperatoire) { $null = $sb.AppendFormat('<li>{0}</li>', (ConvertTo-HtmlSecurise $e)) }
    $null = $sb.Append('</ol><h2>À vérifier à la main</h2><ul>')
    foreach ($v in $VerificationsManuelles) { $null = $sb.AppendFormat('<li>&#9744; {0}</li>', (ConvertTo-HtmlSecurise $v)) }
    $null = $sb.Append('</ul></body></html>')

    [IO.File]::WriteAllText($Chemin, $sb.ToString(), (New-Object System.Text.UTF8Encoding $true))
}

function Write-Resume {
    param([object[]]$Resultats, [object]$Verdict)
    $couleurs = @{ 'OK' = 'Green'; 'ATTENTION' = 'Yellow'; 'PROBLEME' = 'Red'; 'NON TESTE' = 'DarkGray' }
    foreach ($r in ($Resultats | Where-Object { $_.Statut -ne 'INFO' })) {
        Write-Host ('[{0,-9}] {1} / {2} : {3}' -f $r.Statut, $r.Categorie, $r.Controle, $r.Detail) -ForegroundColor $couleurs[$r.Statut]
    }
    Write-Host ''
    Write-Host ('VERDICT : {0} — {1}' -f $Verdict.Statut, $Verdict.Message) -ForegroundColor $couleurs[$Verdict.Statut]
}

# --- Point d'entrée -------------------------------------------------------------------------
function Invoke-Diagnostic {
    param(
        [string]$OutputDir, [int]$JoursHistorique = 30, [int]$DureeCharge = 180,
        [string]$Smartctl = '', [switch]$NoOpen
    )
    $ErrorActionPreference = 'Stop'
    $script:Resultats = New-Object System.Collections.Generic.List[object]

    $estAdmin = Test-EstAdmin
    if (-not $estAdmin) {
        Write-Warning 'Sans droits administrateur : SMART, TPM, Secure Boot et BitLocker ne seront pas contrôlés.'
    }
    Write-Host 'Diagnostic en cours...'

    Invoke-Controle 'Système'        { Test-Systeme }
    Invoke-Controle 'Système'        { Test-Activation }
    Invoke-Controle 'Processeur'     { Test-Processeur }
    Invoke-Controle 'Mémoire'        { Test-Memoire }
    Invoke-Controle 'Disques'        { Test-Disques -EstAdmin $estAdmin }
    Invoke-Controle 'Disques'        { Test-Smartctl -Exe (Find-Smartctl -Chemin $Smartctl) -EstAdmin $estAdmin }
    Invoke-Controle 'Batterie'       { Test-Batterie }
    Invoke-Controle 'Graphique'      { Test-Graphique }
    Invoke-Controle 'Stabilité'      { Test-Stabilite -Jours $JoursHistorique }
    Invoke-Controle 'Sécurité'       { Test-Rattachement }
    Invoke-Controle 'Sécurité'       { Test-PriseEnMain }
    Invoke-Controle 'Sécurité'       { Test-SecuriteAdmin -EstAdmin $estAdmin }
    Invoke-Controle 'Périphériques'  { Test-Peripheriques }
    Invoke-Controle 'Réseau'         { Test-Reseau }
    Invoke-Controle 'Test de charge' { Test-Charge -DureeSecondes $DureeCharge }

    $resultats = $script:Resultats.ToArray()
    $verdict = Get-Verdict -Resultats $resultats

    if ([string]::IsNullOrWhiteSpace($OutputDir) -or -not (Test-Path -LiteralPath $OutputDir)) {
        $OutputDir = (Get-Location).Path
    }
    $chemin = Join-Path $OutputDir ('Diagnostic-PC_{0}_{1:yyyyMMdd-HHmm}.html' -f $env:COMPUTERNAME, (Get-Date))
    $parametres = "historique $JoursHistorique j, test de charge $DureeCharge s"
    Export-RapportHtml -Resultats $resultats -Verdict $verdict -EstAdmin $estAdmin -Chemin $chemin -Parametres $parametres

    Write-Resume -Resultats $resultats -Verdict $verdict
    Write-Host "Rapport : $chemin"
    if (-not $NoOpen) { Invoke-Item -LiteralPath $chemin }
    return $verdict.Code
}

# Lancé directement : exécute le diagnostic. Chargé avec « . » : définit seulement les fonctions (tests).
if ($MyInvocation.InvocationName -ne '.') {
    exit (Invoke-Diagnostic -OutputDir $OutputDir -JoursHistorique $JoursHistorique -DureeCharge $DureeCharge `
            -Smartctl $Smartctl -NoOpen:$NoOpen)
}
