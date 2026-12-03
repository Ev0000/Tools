#Requires -Version 5.1
<#
.SYNOPSIS
    Collecte en une commande les informations utiles pour diagnostiquer un PC Windows 10/11
    et produit un rapport Markdown prêt à être envoyé à une IA.

.DESCRIPTION
    Lecture seule : le script ne modifie rien sur la machine.
    Il dépose TOUJOURS sur le Bureau de l'utilisateur une archive Diagnostic_<PC>_<date>.zip contenant :
      - Rapport.md        : le rapport principal, à donner à l'IA
      - Echantillons.csv  : mesures de performance seconde par seconde
      - annexes           : dxdiag, msinfo32, rapports énergie/batterie (avec -Complet)

    À lancer de préférence dans un PowerShell "Exécuter en tant qu'administrateur"
    (sinon certaines sections sont incomplètes : santé des disques, rapports noyau, pilotes...).

.PARAMETER Symptome
    Description libre du problème, recopiée en tête du rapport.
.PARAMETER Incidents
    Dates/heures approximatives des incidents, ex. "03/12 14h32, 03/12 15h10".
    C'est l'information la plus utile pour que l'IA corrèle les événements.
.PARAMETER Jours
    Nombre de jours d'historique analysés (défaut 7).
.PARAMETER Echantillon
    Durée en secondes de la mesure de performance (défaut 30).
    Mettre 600 ou plus pour surveiller la machine pendant qu'on l'utilise et capter un blocage.
.PARAMETER Complet
    Ajoute dxdiag, msinfo32, DISM CheckHealth, rapports énergie, veille et batterie (plus long).
.PARAMETER Anonymiser
    Masque nom d'utilisateur, nom du PC, domaine, numéros de série, IP privées, MAC et e-mails.
.PARAMETER Sortie
    Dossier où créer le rapport (défaut : Bureau de l'utilisateur connecté à la session,
    même si le script est lancé avec un autre compte administrateur).
.PARAMETER Destinataire
    Adresse à laquelle préparer le mail. Mets ta propre adresse comme valeur par défaut ci-dessous.
.PARAMETER SansMail
    Ne pas préparer de mail Outlook, seulement déposer le rapport sur le Bureau.

.NOTES
    Envoi par mail : si Outlook classique est installé ET configuré avec au moins un compte pour
    l'utilisateur de la session (et qu'il n'est pas passé au "nouvel Outlook"), le script ouvre
    un mail prêt à partir, pièce jointe incluse. L'utilisateur n'a plus qu'à cliquer sur Envoyer.
    Sinon, le rapport reste simplement sur son Bureau.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Collecte-Diagnostic.ps1 -Symptome "Écran figé ou clavier/souris bloqués quelques secondes" -Incidents "aujourd'hui vers 14h30 et 15h10" -Anonymiser

.EXAMPLE
    # Surveillance de 15 minutes en utilisant le PC normalement, avec annexes complètes
    powershell -ExecutionPolicy Bypass -File .\Collecte-Diagnostic.ps1 -Echantillon 900 -Complet
#>
[CmdletBinding()]
param(
    [string]$Symptome = '',
    [string]$Incidents = '',
    [int]$Jours = 7,
    [int]$Echantillon = 30,
    [switch]$Complet,
    [switch]$Anonymiser,
    [string]$Sortie = '',
    [string]$Destinataire = 'cyrille@parinaud.com',
    [switch]$SansMail
)

$ErrorActionPreference = 'Continue'
$ProgressPreference    = 'SilentlyContinue'
$debutScript = Get-Date
$depuis      = (Get-Date).AddDays(-$Jours)
$estAdmin    = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)

# ---------------------------------------------------------------- Utilisateur de la session
# Le script peut tourner avec un compte admin différent : on cible l'utilisateur à qui
# appartient l'Explorateur de la session en cours (fonctionne aussi en bureau à distance).

function Get-UtilisateurSession {
    $session = (Get-Process -Id $PID).SessionId
    $explorers = @(Get-CimInstance Win32_Process -Filter "Name='explorer.exe'" -ErrorAction SilentlyContinue)
    $exp = $explorers | Where-Object { $_.SessionId -eq $session } | Select-Object -First 1
    if (-not $exp) { $exp = $explorers | Select-Object -First 1 }
    if (-not $exp) { return $null }
    $owner = Invoke-CimMethod -InputObject $exp -MethodName GetOwner
    $sid   = (Invoke-CimMethod -InputObject $exp -MethodName GetOwnerSid).Sid
    $profil = (Get-CimInstance Win32_UserProfile -Filter "SID='$sid'" -ErrorAction SilentlyContinue).LocalPath
    $bureau = $null
    $cle = Get-Item "Registry::HKEY_USERS\$sid\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders" -ErrorAction SilentlyContinue
    if ($cle) {
        $brut = $cle.GetValue('Desktop', $null, 'DoNotExpandEnvironmentNames')
        if ($brut) { $bureau = $brut -replace '%USERPROFILE%', $profil }
    }
    if (-not $bureau -or -not (Test-Path $bureau)) { $bureau = Join-Path $profil 'Desktop' }
    [pscustomobject]@{
        Compte  = "$($owner.Domain)\$($owner.User)"
        Sid     = $sid
        Profil  = $profil
        Bureau  = $bureau
        EstMoi  = ($sid -eq [Security.Principal.WindowsIdentity]::GetCurrent().User.Value)
    }
}

$utilisateur = Get-UtilisateurSession
if (-not $Sortie) {
    $Sortie = if ($utilisateur -and (Test-Path $utilisateur.Bureau)) { $utilisateur.Bureau } else { [Environment]::GetFolderPath('Desktop') }
}

$nomPc = if ($Anonymiser) { 'PC' } else { $env:COMPUTERNAME }
$nomBase = "Diagnostic_{0}_{1}" -f $nomPc, (Get-Date -Format 'yyyyMMdd_HHmmss')
# Dossier de travail dans le TEMP de l'utilisateur de la session (lisible par lui pour le mail)
$tempUtil = if ($utilisateur) { Join-Path $utilisateur.Profil 'AppData\Local\Temp' } else { $null }
$tempBase = if ($tempUtil -and (Test-Path $tempUtil)) { $tempUtil } else { $env:TEMP }
$dossier = Join-Path $tempBase $nomBase
$zip = Join-Path $Sortie "$nomBase.zip"
New-Item -ItemType Directory -Path $dossier -Force | Out-Null
$fichierRapport = Join-Path $dossier 'Rapport.md'
$sb = New-Object System.Text.StringBuilder

# ---------------------------------------------------------------- Outils

function Ecrire([string]$Texte) { [void]$sb.AppendLine($Texte) }

function Titre([string]$Texte) {
    Write-Host "`n$Texte" -ForegroundColor Yellow
    Ecrire ''
    Ecrire "## $Texte"
}

function Section {
    param([string]$Titre, [scriptblock]$Bloc, [int]$Largeur = 250)
    Write-Host "  - $Titre" -ForegroundColor Cyan
    Ecrire ''
    Ecrire "### $Titre"
    try {
        $res = & $Bloc
        $txt = ($res | Out-String -Width $Largeur).Trim()
        if ([string]::IsNullOrWhiteSpace($txt)) { $txt = '(rien à signaler)' }
        Ecrire '```'
        Ecrire $txt
        Ecrire '```'
    } catch {
        Ecrire "_Collecte impossible : $($_.Exception.Message)_"
    }
}

function Format-Evts {
    param([Parameter(ValueFromPipeline = $true)]$Evt, [int]$Long = 220)
    process {
        if ($null -eq $Evt) { return }
        $m = ([string]$Evt.Message -replace '\s+', ' ').Trim()
        if ($m.Length -gt $Long) { $m = $m.Substring(0, $Long) + '...' }
        '{0} | {1} | {2} | {3} | {4}' -f $Evt.TimeCreated.ToString('yyyy-MM-dd HH:mm:ss'),
            ($Evt.ProviderName -replace '^Microsoft-Windows-', ''), $Evt.Id, $Evt.LevelDisplayName, $m
    }
}

function Lire-Evts([hashtable]$Filtre, [int]$Max = 3000) {
    $Filtre['StartTime'] = $depuis
    @(Get-WinEvent -FilterHashtable $Filtre -MaxEvents $Max -ErrorAction SilentlyContinue)
}

function Date-Courte($d) { if ($d) { ([datetime]$d).ToString('yyyy-MM-dd') } else { '' } }

function Lister-Fichiers([string]$Chemin, [switch]$Recursif) {
    if (-not (Test-Path $Chemin)) { return "$Chemin : absent ou inaccessible" }
    $f = Get-ChildItem -Path $Chemin -File -Recurse:$Recursif -ErrorAction SilentlyContinue |
         Sort-Object LastWriteTime -Descending | Select-Object -First 40
    if (-not $f) { return "$Chemin : vide" }
    $f | Select-Object @{n='Date';e={$_.LastWriteTime.ToString('yyyy-MM-dd HH:mm')}},
                       @{n='Taille (Ko)';e={[math]::Round($_.Length/1KB)}}, FullName | Format-Table -AutoSize
}

# ---------------------------------------------------------------- En-tête

Write-Host "Collecte de diagnostic - le résultat sera déposé ici : $zip" -ForegroundColor Green
if (-not $estAdmin) {
    Write-Warning "Pas lancé en administrateur : certaines sections seront incomplètes."
}

$os = Get-CimInstance Win32_OperatingSystem

Ecrire '# Rapport de diagnostic Windows'
Ecrire ''
Ecrire "- Généré le : $((Get-Date).ToString('yyyy-MM-dd HH:mm:ss')) (fuseau : $((Get-TimeZone).Id))"
Ecrire "- Machine : $nomPc"
Ecrire "- Système : $($os.Caption) build $($os.BuildNumber)"
Ecrire "- Droits administrateur : $(if ($estAdmin) {'oui'} else {'NON (rapport partiel)'})"
Ecrire "- Période analysée : $($depuis.ToString('yyyy-MM-dd HH:mm')) -> maintenant ($Jours jours)"
Ecrire ''
Ecrire '## Symptômes décrits par l''utilisateur'
Ecrire $(if ($Symptome) { $Symptome } else { '_Non renseigné._' })
Ecrire ''
Ecrire '## Heures approximatives des incidents'
Ecrire $(if ($Incidents) { $Incidents } else { '_Non renseigné._' })
Ecrire ''
Ecrire '## Comment lire ce rapport'
Ecrire '- Rapport généré automatiquement par un script PowerShell en lecture seule, sur la machine décrite ci-dessus. Les sections sont toujours les mêmes, quel que soit le problème : leur présence ne signifie pas qu''elles sont concernées.'
Ecrire '- Toutes les heures sont en heure locale de la machine (fuseau indiqué plus haut), au format AAAA-MM-JJ HH:MM:SS.'
Ecrire '- Lignes d''événements : `date | source | ID | niveau | message`. Le préfixe "Microsoft-Windows-" des sources est retiré, et les messages sont tronqués (signalé par "...").'
Ecrire '- Les listes sont limitées en nombre (les plus récents d''abord). Une liste qui atteint sa limite peut être incomplète.'
Ecrire '- "(rien à signaler)" signifie que la collecte a fonctionné mais n''a rien trouvé. "_Collecte impossible_" signifie que l''information n''a pas pu être lue.'
Ecrire '- Sans droits administrateur, certaines sections sont vides ou partielles (cela est indiqué).'
Ecrire '- Section Performances : mesure ponctuelle pendant l''exécution du script, une mesure toutes les 1 à 2 secondes environ, en pourcentage sauf indication (Mo, pages/s, longueur de file). La mesure complète est dans Echantillons.csv si le fichier est joint.'
Ecrire '- Si le rapport est anonymisé, les valeurs masquées apparaissent sous la forme <MASQUE>, <IP>, <MAC> ou <EMAIL>.'
Ecrire '- Les symptômes et heures d''incident ci-dessus sont saisis librement par la personne qui a lancé le script ; ils peuvent être absents ou approximatifs.'

# ---------------------------------------------------------------- Lecture des journaux (une seule fois)

Write-Host "`nLecture des journaux d'événements..." -ForegroundColor Yellow
$evSys     = Lire-Evts @{ LogName = 'System';      Level = 1,2,3 } 4000
$evApp     = Lire-Evts @{ LogName = 'Application'; Level = 1,2,3 } 4000
$evSysInfo = Lire-Evts @{ LogName = 'System'; Id = 1,12,13,41,42,107,109,506,507,1074,6005,6006,6008 } 1500 |
             Where-Object { $_.ProviderName -match 'Kernel-General|Kernel-Power|Power-Troubleshooter|User32|EventLog' }
$evPnpCfg  = Lire-Evts @{ LogName = 'Microsoft-Windows-Kernel-PnP/Configuration' } 3000 |
             Where-Object { $_.Message -match 'USB|HID|BTH' }
$evUserPnp = Lire-Evts @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-UserPnp' } 300
$pnp       = @(Get-CimInstance Win32_PnPEntity -ErrorAction SilentlyContinue)

# ================================================================ 1. Système

# ---------------------------------------------------------------- Aides inventaire matériel

$typesRam    = @{ 20='DDR'; 21='DDR2'; 24='DDR3'; 26='DDR4'; 27='LPDDR'; 28='LPDDR2'; 29='LPDDR3'; 30='LPDDR4'; 34='DDR5'; 35='LPDDR5' }
$formatsRam  = @{ 8='DIMM'; 12='SODIMM'; 13='SRIMM'; 9='SIMM'; 11='RIMM' }
$fabsJedec   = @{ '80CE'='Samsung'; 'CE00'='Samsung'; '802C'='Micron'; '2C00'='Micron'; '80AD'='SK hynix'; 'AD00'='SK hynix';
                  '0198'='Kingston'; '9801'='Kingston'; '859B'='Crucial'; '9B05'='Crucial'; '04CB'='ADATA'; 'CB04'='ADATA';
                  '029E'='Corsair'; '9E02'='Corsair'; '04CD'='G.Skill'; 'CD04'='G.Skill'; '8551'='Qimonda'; '0B83'='Nanya' }
$typesChassis = @{ 3='Bureau'; 4='Bureau compact'; 5='Pizza box'; 6='Mini-tour'; 7='Tour'; 8='Portable'; 9='Portable'; 10='Portable';
                   11='Ordinateur de poche'; 13='Tout-en-un'; 14='Ultra-portable'; 15='Compact'; 30='Tablette'; 31='Convertible';
                   32='Détachable'; 35='Mini PC'; 36='Stick PC' }

$barrettes = @(Get-CimInstance Win32_PhysicalMemory -ErrorAction SilentlyContinue)

function Decrire-Barrette($b) {
    $code = [int]$b.SMBIOSMemoryType
    if (-not $typesRam.ContainsKey($code)) { $code = [int]$b.MemoryType }
    $type = if ($typesRam.ContainsKey($code)) { $typesRam[$code] } else { 'type inconnu' }
    $format = if ($formatsRam.ContainsKey([int]$b.FormFactor)) { $formatsRam[[int]$b.FormFactor] }
              elseif ($type -like 'LPDDR*') { 'Soudée' } else { 'Format inconnu' }
    '{0} {1}-{2} {3} Go' -f $format, $type, $b.Speed, [math]::Round($b.Capacity / 1GB)
}

function Fabricant-Ram([string]$f) {
    $f = "$f".Trim()
    $cle = $f.ToUpper() -replace '^0X', ''
    if ($cle.Length -ge 4 -and $fabsJedec.ContainsKey($cle.Substring(0, 4))) { return $fabsJedec[$cle.Substring(0, 4)] }
    $f
}

function Emplacements-Ram {
    $n = (Get-CimInstance Win32_PhysicalMemoryArray -ErrorAction SilentlyContinue | Where-Object { $_.Use -eq 3 } |
          Measure-Object MemoryDevices -Sum).Sum
    if ($n) { [int]$n } else { $null }
}

function Resume-Ram {
    $total = [math]::Round(($barrettes | Measure-Object Capacity -Sum).Sum / 1GB)
    $groupes = $barrettes | Group-Object { Decrire-Barrette $_ } | ForEach-Object { '{0} x {1}' -f $_.Count, $_.Name }
    $empl = Emplacements-Ram
    $occ = if ($empl) { " - $($barrettes.Count)/$empl emplacements occupés" } else { '' }
    "$total Go = $($groupes -join ' + ')$occ"
}

function Lire-Batterie {
    # Le rapport powercfg est plus fiable que les classes WMI (vides sur beaucoup de portables)
    $xmlFichier = Join-Path $env:TEMP "batterie_$PID.xml"
    powercfg /batteryreport /xml /output $xmlFichier 2>&1 | Out-Null
    if (-not (Test-Path $xmlFichier)) { return }
    try { [xml]$x = Get-Content $xmlFichier -Raw } catch { return }
    Remove-Item $xmlFichier -Force -ErrorAction SilentlyContinue
    foreach ($b in @($x.BatteryReport.Batteries.Battery)) {
        if (-not $b -or -not $b.DesignCapacity) { continue }
        $d = [double]$b.DesignCapacity; $f = [double]$b.FullChargeCapacity
        [pscustomobject][ordered]@{
            Fabricant               = $b.Manufacturer
            Modele                  = $b.Id
            Chimie                  = $b.Chemistry
            'Capacite origine mWh'  = $d
            'Capacite actuelle mWh' = $f
            'Sante %'               = $(if ($d) { [math]::Round(100 * $f / $d) })
            Cycles                  = $b.CycleCount
        }
    }
}

function Type-Chassis {
    $t = (Get-CimInstance Win32_SystemEnclosure -ErrorAction SilentlyContinue | Select-Object -First 1).ChassisTypes | Select-Object -First 1
    if ($typesChassis.ContainsKey([int]$t)) { $typesChassis[[int]$t] } else { "type $t" }
}

$batteries = @(Lire-Batterie)

# Mémoire vidéo réelle (Win32_VideoController plafonne à 4 Go) : lue dans le registre des pilotes d'affichage
$infoGpu = @(Get-ChildItem 'HKLM:\SYSTEM\CurrentControlSet\Control\Class\{4d36e968-e325-11ce-bfc1-08002be10318}' -ErrorAction SilentlyContinue |
    Where-Object { $_.PSChildName -match '^\d{4}$' } | ForEach-Object {
        $p = Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue
        if ($p.DriverDesc) {
            $vram = $p.'HardwareInformation.qwMemorySize'
            if (-not $vram) { $vram = $p.'HardwareInformation.MemorySize' }
            if ($vram -is [byte[]]) { $vram = if ($vram.Length -ge 8) { [BitConverter]::ToUInt64($vram, 0) } else { [BitConverter]::ToUInt32($vram, 0) } }
            [pscustomobject]@{ Nom = $p.DriverDesc; VRAM_Go = $(if ($vram) { [math]::Round([double]$vram / 1GB, 1) } else { $null }) }
        }
    } | Sort-Object Nom -Unique)

Titre '1. Système et matériel'

Section 'Résumé matériel' {
    $cs = Get-CimInstance Win32_ComputerSystem
    $cpu = Get-CimInstance Win32_Processor | Select-Object -First 1
    $gpus = $infoGpu | ForEach-Object { if ($_.VRAM_Go) { "$($_.Nom) ($($_.VRAM_Go) Go)" } else { $_.Nom } }
    $ecrans = Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorID -ErrorAction SilentlyContinue |
              ForEach-Object { $n = (($_.UserFriendlyName | Where-Object { $_ -ne 0 } | ForEach-Object { [char]$_ }) -join '').Trim()
                               if ($n) { $n } else { 'Écran intégré' } }
    $disques = Get-PhysicalDisk -ErrorAction SilentlyContinue | ForEach-Object { '{0} {1} {2} Go ({3})' -f $_.BusType, $_.FriendlyName, [math]::Round($_.Size/1GB), $_.MediaType }
    [pscustomobject][ordered]@{
        Machine     = "$($cs.Manufacturer) $($cs.Model) - $(Type-Chassis)"
        Processeur  = "$($cpu.Name.Trim()) - $($cpu.NumberOfCores) cœurs / $($cpu.NumberOfLogicalProcessors) threads"
        RAM         = Resume-Ram
        Stockage    = ($disques -join ' + ')
        Graphique   = ($gpus -join ' + ')
        Ecrans      = ($ecrans -join ' + ')
        Batterie    = $(if ($batteries.Count) { ($batteries | ForEach-Object { "santé $($_.'Sante %') % - $($_.Cycles) cycles" }) -join ' + ' } else { 'aucune' })
        Firmware    = "$($env:firmware_type)"
    } | Format-List
}

Section 'Windows' {
    $cv = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction SilentlyContinue
    $up = (Get-Date) - $os.LastBootUpTime
    [pscustomobject]@{
        Edition          = $os.Caption
        Version          = $cv.DisplayVersion
        Build            = "$($cv.CurrentBuild).$($cv.UBR)"
        Architecture     = $os.OSArchitecture
        Installe_le      = Date-Courte $os.InstallDate
        Dernier_demarrage = $os.LastBootUpTime.ToString('yyyy-MM-dd HH:mm')
        Allume_depuis    = '{0} j {1} h {2} min' -f $up.Days, $up.Hours, $up.Minutes
        Langue           = (Get-Culture).Name
    } | Format-List
}

Section 'Machine, carte mère et BIOS' {
    $cs = Get-CimInstance Win32_ComputerSystem
    $bios = Get-CimInstance Win32_BIOS
    $bb = Get-CimInstance Win32_BaseBoard
    [pscustomobject]@{
        Fabricant     = $cs.Manufacturer
        Modele        = $cs.Model
        Carte_mere    = "$($bb.Manufacturer) $($bb.Product) $($bb.Version)"
        BIOS          = "$($bios.Manufacturer) $($bios.SMBIOSBIOSVersion)"
        Date_BIOS     = Date-Courte $bios.ReleaseDate
        Serie_BIOS    = $bios.SerialNumber
        Serie_carte   = $bb.SerialNumber
        Hyperviseur   = $cs.HypervisorPresent
    } | Format-List
}

Section 'Processeur' {
    Get-CimInstance Win32_Processor | Select-Object @{n='Modele';e={$_.Name.Trim()}}, Manufacturer, SocketDesignation,
        @{n='Coeurs';e={$_.NumberOfCores}}, @{n='Threads';e={$_.NumberOfLogicalProcessors}},
        @{n='Frequence max (MHz)';e={$_.MaxClockSpeed}}, @{n='Cache L2 (Ko)';e={$_.L2CacheSize}}, @{n='Cache L3 (Ko)';e={$_.L3CacheSize}},
        @{n='Virtualisation activee';e={$_.VirtualizationFirmwareEnabled}}, CurrentClockSpeed, LoadPercentage | Format-List
}

Section 'Mémoire vive : barrettes installées' {
    $total = [math]::Round(($barrettes | Measure-Object Capacity -Sum).Sum / 1GB)
    $tableau = Get-CimInstance Win32_PhysicalMemoryArray -ErrorAction SilentlyContinue | Where-Object { $_.Use -eq 3 }
    $max = ($tableau | Measure-Object MaxCapacityEx -Sum).Sum
    "Total installé : $total Go - Libre actuellement : $([math]::Round($os.FreePhysicalMemory / 1MB, 1)) Go"
    "Emplacements : $($barrettes.Count) occupé(s) sur $(Emplacements-Ram)$(if ($max) { " - capacité maximale annoncée : $([math]::Round($max / 1MB)) Go" })"
    ''
    $barrettes | Select-Object @{n='Emplacement';e={"$($_.DeviceLocator) $($_.BankLabel)".Trim()}},
        @{n='Description';e={Decrire-Barrette $_}},
        @{n='Vitesse reelle (MT/s)';e={$_.ConfiguredClockSpeed}},
        @{n='Fabricant';e={Fabricant-Ram $_.Manufacturer}},
        @{n='Reference';e={"$($_.PartNumber)".Trim()}},
        @{n='N° serie';e={"$($_.SerialNumber)".Trim()}} | Format-Table -AutoSize
    'Fichier d''échange :'
    Get-CimInstance Win32_PageFileUsage | Select-Object Name, AllocatedBaseSize, CurrentUsage, PeakUsage | Format-Table -AutoSize
}

Section 'Cartes graphiques (mémoire vidéo réelle)' {
    $infoGpu | Format-Table -AutoSize
}

Section 'Stockage : disques installés' {
    Get-PhysicalDisk -ErrorAction SilentlyContinue | Select-Object @{n='Modele';e={$_.FriendlyName}}, BusType, MediaType,
        @{n='Go';e={[math]::Round($_.Size/1GB)}}, FirmwareVersion, @{n='N° serie';e={"$($_.SerialNumber)".Trim()}},
        @{n='Tours/min';e={ if ($_.SpindleSpeed -and $_.SpindleSpeed -lt 100000) { $_.SpindleSpeed } }} | Format-Table -AutoSize
}

Section 'Réseau, audio, caméras, Bluetooth' {
    'Cartes réseau physiques :'
    Get-NetAdapter -Physical -ErrorAction SilentlyContinue | Select-Object Name, InterfaceDescription, MediaType | Format-Table -AutoSize
    'Audio :'
    Get-CimInstance Win32_SoundDevice | Select-Object Name, Manufacturer | Format-Table -AutoSize
    'Caméras :'
    $pnp | Where-Object { $_.PNPClass -eq 'Camera' -or $_.Service -eq 'usbvideo' } | Select-Object Name, Status | Format-Table -AutoSize
    'Adaptateur Bluetooth :'
    $pnp | Where-Object { $_.PNPClass -eq 'Bluetooth' -and $_.DeviceID -match '^(USB|PCI)\\' } | Select-Object Name, Manufacturer, Status | Format-Table -AutoSize
    'Appareils Bluetooth appairés :'
    $pnp | Where-Object { $_.PNPClass -eq 'Bluetooth' -and $_.DeviceID -match '^(BTHENUM\\DEV_|BTHLE\\DEV_)' } | Select-Object Name, Status | Sort-Object Name -Unique | Format-Table -AutoSize
}

Section 'Batterie (usure)' {
    if ($batteries.Count) { $batteries | Format-List } else { 'Pas de batterie détectée.' }
}

Section 'Sécurité matérielle (TPM, démarrage sécurisé)' {
    $tpm = Get-CimInstance -Namespace root\cimv2\security\microsofttpm -ClassName Win32_Tpm -ErrorAction SilentlyContinue
    $secure = try { Confirm-SecureBootUEFI -ErrorAction Stop } catch { 'indisponible (BIOS hérité ou droits administrateur requis)' }
    [pscustomobject]@{
        'Mode firmware'        = $env:firmware_type
        'Démarrage sécurisé'   = $secure
        'TPM présent'          = [bool]$tpm
        'TPM version'          = $tpm.SpecVersion
        'TPM fabricant'        = $tpm.ManufacturerIdTxt
        'TPM activé'           = $(if ($tpm) { $tpm.IsEnabled_InitialValue })
    } | Format-List
}

Section 'Santé des disques' {
    Get-PhysicalDisk | Select-Object FriendlyName, MediaType, BusType, HealthStatus, OperationalStatus,
        @{n='Go';e={[math]::Round($_.Size/1GB)}} | Format-Table -AutoSize
    if ($estAdmin) {
        'Compteurs de fiabilité :'
        Get-PhysicalDisk | Get-StorageReliabilityCounter -ErrorAction SilentlyContinue |
            Select-Object DeviceId, Temperature, TemperatureMax, Wear, ReadErrorsTotal, WriteErrorsTotal,
                ReadErrorsUncorrected, PowerOnHours | Format-Table -AutoSize
    } else { '(compteurs de fiabilité : nécessitent les droits administrateur)' }
}

Section 'Volumes' {
    Get-Volume | Where-Object { $_.DriveLetter } | Select-Object DriveLetter, FileSystemLabel, FileSystem, HealthStatus,
        @{n='Go';e={[math]::Round($_.Size/1GB)}}, @{n='Libre Go';e={[math]::Round($_.SizeRemaining/1GB)}},
        @{n='% libre';e={ if ($_.Size) { [math]::Round(100*$_.SizeRemaining/$_.Size) } }} | Format-Table -AutoSize
}

# ================================================================ 2. Affichage

Titre '2. Affichage'

Section 'Cartes graphiques' {
    Get-CimInstance Win32_VideoController | Select-Object Name, DriverVersion,
        @{n='DateDriver';e={Date-Courte $_.DriverDate}}, VideoModeDescription, CurrentRefreshRate, Status | Format-List
}

Section 'Écrans connectés' {
    $connex = @{ -2='Non initialisé'; -1='Autre'; 0='VGA'; 4='DVI'; 5='HDMI'; 6='LVDS'; 10='DisplayPort'; 11='DisplayPort interne'; 15='Miracast'; 16='Indirect' }
    $params = @(Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorConnectionParams -ErrorAction SilentlyContinue)
    Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorID -ErrorAction SilentlyContinue | ForEach-Object {
        $id = $_.InstanceName
        $p = $params | Where-Object { $_.InstanceName -eq $id }
        $tech = if ($p) { [long]$p.VideoOutputTechnology } else { $null }
        [pscustomobject]@{
            Fabricant = (($_.ManufacturerName | Where-Object { $_ -ne 0 } | ForEach-Object { [char]$_ }) -join '')
            Modele    = (($_.UserFriendlyName | Where-Object { $_ -ne 0 } | ForEach-Object { [char]$_ }) -join '')
            Annee     = $_.YearOfManufacture
            Connexion = if ($null -eq $tech) { '' } elseif ($tech -ge 2147483648) { 'Interne' } elseif ($connex.ContainsKey([int]$tech)) { $connex[[int]$tech] } else { "code $tech" }
            Actif     = $_.Active
        }
    } | Format-Table -AutoSize
}

Section 'Réglages graphiques (registre)' {
    $gd  = Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\GraphicsDrivers' -ErrorAction SilentlyContinue
    $dwm = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\Dwm' -ErrorAction SilentlyContinue
    '(vide = valeur par défaut de Windows)'
    [pscustomobject]@{
        'Planification GPU matérielle HAGS (HwSchMode : 2=activé, 1=désactivé)' = $gd.HwSchMode
        'TdrDelay (délai avant réinitialisation du pilote, s)'                    = $gd.TdrDelay
        'TdrLevel'                                                                 = $gd.TdrLevel
        'MPO (OverlayTestMode : 5=désactivé)'                                      = $dwm.OverlayTestMode
    } | Format-List
}

# ================================================================ 3. Périphériques

Titre '3. Périphériques, USB et entrées (clavier/souris)'

Section 'Périphériques en erreur (Gestionnaire de périphériques)' {
    $pnp | Where-Object { $_.ConfigManagerErrorCode -ne 0 } |
        Select-Object PNPClass, Name, ConfigManagerErrorCode, Status, DeviceID | Format-Table -AutoSize -Wrap
}

Section 'Clavier, souris, HID, USB, Bluetooth, écrans' {
    $pnp | Where-Object { $_.PNPClass -in 'Keyboard','Mouse','HIDClass','USB','Bluetooth','Monitor','Display' } |
        Sort-Object PNPClass, Name | Select-Object PNPClass, Name, Status, Manufacturer | Format-Table -AutoSize
}

Section 'Pilotes (affichage, entrées, USB, Bluetooth)' {
    Get-CimInstance Win32_PnPSignedDriver -ErrorAction SilentlyContinue |
        Where-Object { $_.DeviceClass -in 'DISPLAY','MONITOR','KEYBOARD','MOUSE','HIDCLASS','USB','BLUETOOTH' } |
        Sort-Object DeviceClass, DeviceName |
        Select-Object DeviceClass, DeviceName, DriverVersion, @{n='Date';e={Date-Courte $_.DriverDate}}, DriverProviderName, InfName |
        Format-Table -AutoSize
}

Section 'Économie d''énergie autorisée sur les périphériques USB/HID ("autoriser l''ordinateur à éteindre ce périphérique")' {
    $parId = @{}
    foreach ($d in $pnp) { if ($d.DeviceID) { $parId[$d.DeviceID.ToUpper()] = $d.Name } }
    Get-CimInstance -Namespace root\wmi -ClassName MSPower_DeviceEnable -ErrorAction SilentlyContinue |
        Where-Object { $_.InstanceName -match 'USB|HID' } | ForEach-Object {
            $cle = ($_.InstanceName -replace '_\d+$', '').ToUpper()
            [pscustomobject]@{ Peripherique = $(if ($parId[$cle]) { $parId[$cle] } else { $cle }); ExtinctionAutorisee = $_.Enable }
        } | Sort-Object Peripherique | Format-Table -AutoSize
}

# ================================================================ 4. Énergie

Titre '4. Gestion de l''énergie'

Section 'Mode d''alimentation actif et états de veille disponibles' {
    powercfg /getactivescheme
    ''
    powercfg /a
    $hb = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager\Power' -ErrorAction SilentlyContinue).HiberbootEnabled
    "Démarrage rapide (HiberbootEnabled) : $hb"
}

Section 'Réglages USB (suspension sélective) du mode actif' {
    powercfg /query SCHEME_CURRENT 2a737441-1930-4402-8d77-b2bebba308a3
}

Section 'Réglages PCI Express (gestion de l''alimentation de l''état de lien)' {
    powercfg /query SCHEME_CURRENT 501a4d13-42af-4429-9fd1-a8218c268e20
}

Section 'Batterie' {
    Get-CimInstance Win32_Battery | Select-Object Name, EstimatedChargeRemaining, BatteryStatus, DesignCapacity, FullChargeCapacity | Format-List
}

# ================================================================ 5. Événements

Titre "5. Journaux d'événements ($Jours derniers jours)"

Section 'Résumé : sources d''erreurs/avertissements les plus fréquentes' {
    ($evSys + $evApp) | Group-Object { '{0} (ID {1}, {2})' -f ($_.ProviderName -replace '^Microsoft-Windows-',''), $_.Id, $_.LevelDisplayName } |
        Sort-Object Count -Descending | Select-Object -First 40 Count, Name | Format-Table -AutoSize
}

Section 'Démarrages, arrêts, veilles, arrêts brutaux' {
    $evSysInfo | Sort-Object TimeCreated -Descending | Select-Object -First 120 | Format-Evts -Long 160
}

Section 'Historique des écrans bleus sur 90 jours (codes d''arrêt)' {
    Get-WinEvent -FilterHashtable @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-WER-SystemErrorReporting'; Id = 1001; StartTime = (Get-Date).AddDays(-90) } -MaxEvents 50 -ErrorAction SilentlyContinue |
        Format-Evts -Long 300
}

Section 'Écrans bleus et arrêts inattendus (BugCheck, Kernel-Power 41, EventLog 6008)' {
    $evSys | Where-Object { $_.Id -eq 1001 -or ($_.ProviderName -match 'Kernel-Power' -and $_.Id -eq 41) -or $_.Id -eq 6008 } |
        Select-Object -First 50 | Format-Evts -Long 400
}

Section 'Pilote graphique (TDR / réinitialisations, DWM)' {
    ($evSys + $evApp) | Where-Object { $_.ProviderName -match '^Display$|nvlddmkm|amdkmd|amdwddmg|igfx|DxgKrnl|Dwm|Desktop Window Manager' } |
        Sort-Object TimeCreated -Descending | Select-Object -First 80 | Format-Evts
}

Section 'Erreurs matérielles (WHEA)' {
    $evSys | Where-Object { $_.ProviderName -match 'WHEA' } | Select-Object -First 50 | Format-Evts -Long 400
}

Section 'Stockage (disque, NTFS, contrôleurs)' {
    $evSys | Where-Object { $_.ProviderName -match '^(disk|Ntfs|storahci|stornvme|iaStor\w*|volmgr|partmgr|StorPort|Microsoft-Windows-StorPort|Microsoft-Windows-Ntfs)$' } |
        Select-Object -First 80 | Format-Evts
}

Section 'USB, HID, clavier, souris, Bluetooth (journal Système)' {
    $evSys | Where-Object { $_.ProviderName -match 'USB|xhci|Hid|kbd|mou|i8042|BTH|Bluetooth|Kernel-PnP' } |
        Select-Object -First 80 | Format-Evts
}

Section 'Connexions / déconnexions de périphériques USB-HID-Bluetooth (Kernel-PnP Configuration)' {
    $evPnpCfg | Select-Object -First 150 | Format-Evts -Long 200
}

Section 'Pilotes installés ou mis à jour récemment (UserPnp)' {
    $evUserPnp | Select-Object -First 60 | Format-Evts -Long 250
}

Section 'Applications plantées ou figées' {
    $evApp | Where-Object { $_.ProviderName -in 'Application Error','Application Hang','Windows Error Reporting' } |
        Select-Object -First 80 | Format-Evts -Long 300
}

Section 'Manque de ressources (Resource-Exhaustion)' {
    $evSys | Where-Object { $_.ProviderName -match 'Resource-Exhaustion' } | Select-Object -First 30 | Format-Evts -Long 400
}

Section 'Chronologie complète des erreurs et avertissements (Système + Application, plus récents d''abord)' {
    ($evSys + $evApp) | Sort-Object TimeCreated -Descending | Select-Object -First 400 | Format-Evts -Long 180
}

# ================================================================ 6. Fiabilité et rapports de plantage

Titre '6. Fiabilité et rapports de plantage'

Section 'Moniteur de fiabilité' {
    $dmtf = [Management.ManagementDateTimeConverter]::ToDmtfDateTime($depuis)
    Get-CimInstance Win32_ReliabilityRecords -Filter "TimeGenerated >= '$dmtf'" -ErrorAction SilentlyContinue |
        Sort-Object TimeGenerated -Descending | Select-Object -First 100 |
        ForEach-Object {
            $m = ([string]$_.Message -replace '\s+', ' ').Trim()
            if ($m.Length -gt 200) { $m = $m.Substring(0, 200) + '...' }
            '{0} | {1} | {2} | {3}' -f $_.TimeGenerated.ToString('yyyy-MM-dd HH:mm:ss'), $_.SourceName, $_.ProductName, $m
        }
}

Section 'Minidumps (écrans bleus)' { Lister-Fichiers "$env:SystemRoot\Minidump" ; if (Test-Path "$env:SystemRoot\MEMORY.DMP") { Get-Item "$env:SystemRoot\MEMORY.DMP" | Select-Object FullName, LastWriteTime, Length } }


Section 'LiveKernelReports (rapports du noyau générés sans écran bleu)' {
    Lister-Fichiers "$env:SystemRoot\LiveKernelReports" -Recursif
}

Section 'Rapports d''erreurs Windows récents (WER)' {
    foreach ($c in "$env:ProgramData\Microsoft\Windows\WER\ReportArchive", "$env:ProgramData\Microsoft\Windows\WER\ReportQueue") {
        if (Test-Path $c) {
            Get-ChildItem $c -Directory -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -ge $depuis } |
                Sort-Object LastWriteTime -Descending | Select-Object -First 40 |
                Select-Object @{n='Date';e={$_.LastWriteTime.ToString('yyyy-MM-dd HH:mm')}}, Name | Format-Table -AutoSize
        }
    }
}

# ================================================================ 7. Logiciels et mises à jour

Titre '7. Logiciels, pilotes et mises à jour'

Section 'Historique Windows Update (60 dernières entrées, pilotes inclus)' {
    $res = @{ 1='En cours'; 2='Réussi'; 3='Réussi avec erreurs'; 4='ÉCHEC'; 5='Annulé' }
    $s = New-Object -ComObject Microsoft.Update.Session
    $r = $s.CreateUpdateSearcher()
    $n = $r.GetTotalHistoryCount()
    if ($n -gt 0) {
        $r.QueryHistory(0, [math]::Min($n, 60)) | Where-Object { $_.Title } | ForEach-Object {
            '{0} | {1} | {2}' -f $_.Date.ToLocalTime().ToString('yyyy-MM-dd HH:mm'), $res[[int]$_.ResultCode], $_.Title
        }
    }
}

Section 'Correctifs installés (Get-HotFix)' {
    Get-HotFix | Sort-Object InstalledOn -Descending | Select-Object -First 25 HotFixID, Description, InstalledOn | Format-Table -AutoSize
}

Section 'Pilotes tiers installés (plus récents d''abord)' {
    if ($estAdmin) {
        Get-WindowsDriver -Online -ErrorAction SilentlyContinue | Sort-Object Date -Descending |
            Select-Object @{n='Date';e={Date-Courte $_.Date}}, ClassName, ProviderName, Version, OriginalFileName |
            ForEach-Object { if ($_.OriginalFileName) { $_.OriginalFileName = Split-Path $_.OriginalFileName -Leaf }; $_ } | Format-Table -AutoSize
    } else { 'Nécessite les droits administrateur.' }
}

Section 'Logiciels installés (plus récents d''abord)' {
    $cles = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
            'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
            'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
    Get-ItemProperty $cles -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -and -not $_.SystemComponent } |
        Sort-Object DisplayName -Unique | Sort-Object InstallDate -Descending |
        Select-Object -First 200 InstallDate, DisplayName, DisplayVersion, Publisher | Format-Table -AutoSize
}

# ================================================================ 8. Démarrage et arrière-plan

Titre '8. Programmes au démarrage, services et tâches'

Section 'Programmes au démarrage' {
    Get-CimInstance Win32_StartupCommand | Select-Object Name, Location, Command | Format-Table -AutoSize -Wrap
}

Section 'Services tiers (hors Windows)' {
    Get-CimInstance Win32_Service | Where-Object { $_.PathName -and $_.PathName -notmatch '\\Windows\\' } |
        Sort-Object State, Name | Select-Object Name, DisplayName, State, StartMode, PathName | Format-Table -AutoSize
}

Section 'Services automatiques arrêtés' {
    Get-CimInstance Win32_Service -Filter "StartMode='Auto' AND State<>'Running'" |
        Select-Object Name, DisplayName, State, ExitCode | Format-Table -AutoSize
}

Section 'Tâches planifiées tierces' {
    Get-ScheduledTask -ErrorAction SilentlyContinue | Where-Object { $_.TaskPath -notlike '\Microsoft\*' } |
        Select-Object TaskName, State, @{n='Action';e={ ($_.Actions | ForEach-Object { "$($_.Execute) $($_.Arguments)" }) -join ' ; ' }} |
        Format-Table -AutoSize -Wrap
}

# ================================================================ 9. Performances

Titre "9. Performances (mesure de $Echantillon s)"

Write-Host "  - Mesure en cours pendant $Echantillon s (utilise le PC normalement ; note l'heure si un blocage survient)..." -ForegroundColor Cyan
$mesures = New-Object System.Collections.Generic.List[object]
$fin = (Get-Date).AddSeconds($Echantillon)
while ((Get-Date) -lt $fin) {
    try {
        $p = Get-CimInstance Win32_PerfFormattedData_PerfOS_Processor -Filter "Name='_Total'"
        $m = Get-CimInstance Win32_PerfFormattedData_PerfOS_Memory
        $d = Get-CimInstance Win32_PerfFormattedData_PerfDisk_PhysicalDisk -Filter "Name='_Total'"
        $g = $null
        try {
            $g = (Get-CimInstance Win32_PerfFormattedData_GPUPerformanceCounters_GPUEngine -ErrorAction Stop |
                  Where-Object { $_.Name -like '*engtype_3D' } | Measure-Object UtilizationPercentage -Sum).Sum
        } catch { }
        $mesures.Add([pscustomobject]@{
            Heure          = (Get-Date).ToString('HH:mm:ss')
            CPU            = [int]$p.PercentProcessorTime
            DPC            = [int]$p.PercentDPCTime
            Interruptions  = [int]$p.PercentInterruptTime
            GPU3D          = if ($null -ne $g) { [int][math]::Min($g, 100) } else { $null }
            RAMLibreMo     = [int]$m.AvailableMBytes
            PagesParSec    = [int]$m.PagesPersec
            DisqueOccupe   = [int][math]::Min($d.PercentDiskTime, 100)
            FileDisque     = [int]$d.CurrentDiskQueueLength
        })
    } catch { }
    Start-Sleep -Milliseconds 700
}
$mesures | Export-Csv -Path (Join-Path $dossier 'Echantillons.csv') -NoTypeInformation -Encoding UTF8 -Delimiter ';'

Section 'Synthèse (min / moyenne / max)' {
    foreach ($c in 'CPU','DPC','Interruptions','GPU3D','RAMLibreMo','PagesParSec','DisqueOccupe','FileDisque') {
        $v = $mesures | Where-Object { $null -ne $_.$c } | Measure-Object $c -Minimum -Maximum -Average
        if ($v.Count) { [pscustomobject]@{ Mesure = $c; Min = $v.Minimum; Moyenne = [math]::Round($v.Average, 1); Max = $v.Maximum } }
    }
}

Section 'Secondes avec valeurs élevées (DPC ou interruptions >= 5 %, CPU >= 90 %, GPU >= 95 %, file disque >= 2)' {
    $mesures | Where-Object { $_.DPC -ge 5 -or $_.Interruptions -ge 5 -or $_.CPU -ge 90 -or $_.GPU3D -ge 95 -or $_.FileDisque -ge 2 } |
        Select-Object -First 100 | Format-Table -AutoSize
}

Section 'Processus : consommation CPU instantanée (top 20)' {
    Get-CimInstance Win32_PerfFormattedData_PerfProc_Process | Where-Object { $_.Name -notin '_Total','Idle' } |
        Sort-Object PercentProcessorTime -Descending | Select-Object -First 20 Name, IDProcess, PercentProcessorTime,
        @{n='RAM Mo';e={[math]::Round($_.WorkingSetPrivate/1MB)}}, HandleCount, ThreadCount | Format-Table -AutoSize
}

Section 'Processus : mémoire (top 20)' {
    Get-Process | Sort-Object WorkingSet64 -Descending | Select-Object -First 20 Name, Id,
        @{n='RAM Mo';e={[math]::Round($_.WorkingSet64/1MB)}}, @{n='CPU total s';e={[math]::Round($_.CPU)}}, Handles,
        @{n='Démarré';e={ try { $_.StartTime.ToString('MM-dd HH:mm') } catch { '' } }} | Format-Table -AutoSize
}

# ================================================================ 10. Réseau (bref)

Titre '10. Réseau'

Section 'Cartes réseau' {
    Get-NetAdapter -ErrorAction SilentlyContinue | Select-Object Name, InterfaceDescription, Status, LinkSpeed, MacAddress,
        DriverVersion, @{n='DateDriver';e={$_.DriverDate}} | Format-Table -AutoSize
}

# ================================================================ 11. Annexes (mode complet)

if ($Complet) {
    Titre '11. Annexes (mode complet)'

    Section 'Intégrité de l''image Windows (DISM CheckHealth)' {
        if ($estAdmin) { DISM /Online /Cleanup-Image /CheckHealth } else { 'Nécessite les droits administrateur.' }
    }

    # Copie des 5 minidumps les plus récents (analyse à faire plus tard avec WinDbg)
    $minidumps = @(Get-ChildItem "$env:SystemRoot\Minidump\*.dmp" -ErrorAction SilentlyContinue |
                   Sort-Object LastWriteTime -Descending | Select-Object -First 5)
    if ($minidumps.Count) {
        $dossierDumps = Join-Path $dossier 'Minidump'
        New-Item -ItemType Directory -Path $dossierDumps -Force | Out-Null
        $minidumps | Copy-Item -Destination $dossierDumps -ErrorAction SilentlyContinue
    }

    Write-Host '  - dxdiag (environ 30 s)' -ForegroundColor Cyan
    $dx = Join-Path $dossier 'dxdiag.txt'
    Start-Process dxdiag -ArgumentList "/t `"$dx`"" -Wait
    $t = 0; while (-not (Test-Path $dx) -and $t -lt 60) { Start-Sleep 1; $t++ }

    Write-Host '  - msinfo32 (peut prendre quelques minutes)' -ForegroundColor Cyan
    Start-Process msinfo32 -ArgumentList "/report `"$(Join-Path $dossier 'msinfo32.txt')`"" -Wait

    if ($estAdmin) {
        Write-Host '  - Rapport énergie (60 s)' -ForegroundColor Cyan
        powercfg /energy /duration 60 /output (Join-Path $dossier 'energie.html') | Out-Null
        powercfg /sleepstudy /output (Join-Path $dossier 'veille.html') | Out-Null
    }
    if (Get-CimInstance Win32_Battery) {
        powercfg /batteryreport /output (Join-Path $dossier 'batterie.html') | Out-Null
    }

    Section 'Fichiers annexes produits' {
        Get-ChildItem $dossier -File | Where-Object { $_.Name -ne 'Rapport.md' } | Select-Object Name, @{n='Ko';e={[math]::Round($_.Length/1KB)}} | Format-Table -AutoSize
    }
}

# ---------------------------------------------------------------- Finalisation

Ecrire ''
Ecrire '---'
Ecrire ("_Collecte terminée en {0:N0} s._" -f ((Get-Date) - $debutScript).TotalSeconds)

$texte = $sb.ToString()

if ($Anonymiser) {
    Write-Host "`nAnonymisation..." -ForegroundColor Yellow
    $bios = Get-CimInstance Win32_BIOS
    $bb = Get-CimInstance Win32_BaseBoard
    $seriesMat = @($barrettes | ForEach-Object { "$($_.SerialNumber)".Trim() }) + @(Get-PhysicalDisk -ErrorAction SilentlyContinue | ForEach-Object { "$($_.SerialNumber)".Trim() })
    $aMasquer = @($env:USERNAME, $env:COMPUTERNAME, $env:USERDOMAIN, $bios.SerialNumber, $bb.SerialNumber) + $seriesMat |
                Where-Object { $_ -and $_.Trim().Length -ge 3 -and $_ -notmatch '^(To be filled|Default|None|System Serial)' } |
                Sort-Object Length -Descending -Unique
    $anonymiserTexte = {
        param([string]$t)
        foreach ($v in $aMasquer) { $t = $t -replace [regex]::Escape($v.Trim()), '<MASQUE>' }
        $t = $t -replace '(?<![\d.])(10|192\.168|172\.(1[6-9]|2\d|3[01]))(\.\d{1,3}){2,3}(?![\d.])', '<IP>'
        $t = $t -replace '\b([0-9A-Fa-f]{2}[:-]){5}[0-9A-Fa-f]{2}\b', '<MAC>'
        $t = $t -replace '[\w.+-]+@[\w-]+\.[\w.-]+', '<EMAIL>'
        $t
    }
    $texte = & $anonymiserTexte $texte
    Get-ChildItem $dossier -File | Where-Object { $_.Extension -in '.txt','.html','.csv' } | ForEach-Object {
        $c = Get-Content $_.FullName -Raw -ErrorAction SilentlyContinue
        if ($c) { Set-Content -Path $_.FullName -Value (& $anonymiserTexte $c) -Encoding UTF8 }
    }
}

Set-Content -Path $fichierRapport -Value $texte -Encoding UTF8

Compress-Archive -Path (Join-Path $dossier '*') -DestinationPath $zip -Force -ErrorAction SilentlyContinue
if (-not (Test-Path $zip)) {
    # Compression impossible : on dépose le dossier tel quel sur le Bureau
    $zip = $null
    Copy-Item $dossier -Destination $Sortie -Recurse -Force
}
$depot = if ($zip) { $zip } else { Join-Path $Sortie $nomBase }

# ---------------------------------------------------------------- Mail Outlook

function Test-OutlookUtilise($u) {
    # Renvoie $null si Outlook classique est utilisable, sinon la raison.
    if (-not $u) { return 'utilisateur de la session introuvable' }
    if (-not (Test-Path 'Registry::HKEY_CLASSES_ROOT\Outlook.Application\CLSID')) { return 'Outlook classique non installé' }
    $hku = "Registry::HKEY_USERS\$($u.Sid)\Software\Microsoft\Office"
    if (-not (Test-Path $hku)) { return 'aucune configuration Office pour cet utilisateur' }
    foreach ($v in '16.0', '15.0') {
        $nouveau = (Get-ItemProperty "$hku\$v\Outlook\Preferences" -ErrorAction SilentlyContinue).UseNewOutlook
        if ($nouveau -eq 1) { return 'l''utilisateur est passé au nouvel Outlook (pas de pilotage par script possible)' }
        # Comptes configurés : profils\<nom>\9375CFF0413111d3B88A00104B2A6676\0000000X (valeur "Account Name")
        $comptes = Get-ChildItem "$hku\$v\Outlook\Profiles\*\9375CFF0413111d3B88A00104B2A6676" -ErrorAction SilentlyContinue |
                   Get-ChildItem -ErrorAction SilentlyContinue |
                   Where-Object { $_.GetValueNames() -contains 'Account Name' }
        if ($comptes) { return $null }
    }
    return 'aucun compte de messagerie configuré dans Outlook'
}

function Preparer-Mail($u, [string[]]$Pieces) {
    # Le mail doit être créé dans la session de l'utilisateur, sans élévation :
    # un PowerShell administrateur ne peut pas piloter l'Outlook de l'utilisateur.
    $cfg = Join-Path $dossier 'mail.json'
    $aide = Join-Path $dossier 'mail.ps1'
    $statut = Join-Path $dossier 'mail.statut'
    $corps = @"
Bonjour,

Voici le rapport de diagnostic du poste $nomPc, généré le $((Get-Date).ToString('dd/MM/yyyy à HH:mm')).

Symptômes : $(if ($Symptome) { $Symptome } else { 'non renseignés' })
Incidents : $(if ($Incidents) { $Incidents } else { 'non renseignés' })

Il suffit de cliquer sur Envoyer.
"@
    [pscustomobject]@{
        A      = $Destinataire
        Objet  = "Diagnostic PC $nomPc - $((Get-Date).ToString('dd/MM/yyyy HH:mm'))"
        Corps  = $corps
        Pieces = $Pieces
        Statut = $statut
    } | ConvertTo-Json | Set-Content -Path $cfg -Encoding UTF8

    @'
param([string]$Config)
$c = Get-Content $Config -Raw -Encoding UTF8 | ConvertFrom-Json
try {
    $ol = New-Object -ComObject Outlook.Application
    if ($ol.Session.Accounts.Count -lt 1) { throw 'aucun compte dans Outlook' }
    $m = $ol.CreateItem(0)
    $m.To = $c.A
    $m.Subject = $c.Objet
    $m.Body = $c.Corps
    foreach ($p in $c.Pieces) { [void]$m.Attachments.Add([string]$p) }
    $m.Display()
    'OK' | Set-Content $c.Statut
} catch {
    "ECHEC : $($_.Exception.Message)" | Set-Content $c.Statut
}
'@ | Set-Content -Path $aide -Encoding UTF8

    $argsPs = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$aide`" -Config `"$cfg`""

    if ($u.EstMoi -and -not $estAdmin) {
        Start-Process powershell.exe -ArgumentList $argsPs -Wait -WindowStyle Hidden
    } elseif ($estAdmin) {
        # Tâche planifiée ponctuelle lancée dans la session de l'utilisateur, sans élévation
        $nomTache = "DiagMail_$([guid]::NewGuid().ToString('N').Substring(0,8))"
        $action = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $argsPs
        $principal = New-ScheduledTaskPrincipal -UserId $u.Compte -LogonType Interactive -RunLevel Limited
        Register-ScheduledTask -TaskName $nomTache -Action $action -Principal $principal -Force | Out-Null
        Start-ScheduledTask -TaskName $nomTache
        $t = 0
        while (-not (Test-Path $statut) -and $t -lt 120) { Start-Sleep 1; $t++ }
        Unregister-ScheduledTask -TaskName $nomTache -Confirm:$false -ErrorAction SilentlyContinue
    } else {
        return 'lancé avec un autre compte sans droits administrateur'
    }

    $res = if (Test-Path $statut) { (Get-Content $statut -Raw).Trim() } else { 'ECHEC : pas de réponse d''Outlook (délai dépassé)' }
    Remove-Item $cfg, $aide, $statut -Force -ErrorAction SilentlyContinue
    if ($res -eq 'OK') { return $null } else { return $res }
}

$mailOk = $false
if (-not $SansMail) {
    Write-Host "`nPréparation du mail Outlook..." -ForegroundColor Yellow
    $raison = Test-OutlookUtilise $utilisateur
    if (-not $raison) {
        # Limite courante des messageries : on évite les pièces jointes > 15 Mo
        $pieces = if ($zip -and (Get-Item $zip).Length -lt 15MB) { @($zip) } else { @($fichierRapport) }
        $raison = Preparer-Mail $utilisateur $pieces
    }
    if ($raison) {
        Write-Host "Mail non préparé : $raison." -ForegroundColor DarkYellow
    } else {
        $mailOk = $true
        Write-Host "Mail prêt dans Outlook, adressé à $Destinataire : il n'y a plus qu'à cliquer sur Envoyer." -ForegroundColor Green
    }
}

Write-Host ''
Write-Host "Terminé en $([math]::Round(((Get-Date) - $debutScript).TotalSeconds)) s." -ForegroundColor Green
Remove-Item $dossier -Recurse -Force -ErrorAction SilentlyContinue
Write-Host "Déposé sur le Bureau : $depot" -ForegroundColor Green
if (-not $mailOk) { Write-Host "Envoie ce fichier (relis-le avant). Il contient Rapport.md." -ForegroundColor Green }
Invoke-Item $Sortie
