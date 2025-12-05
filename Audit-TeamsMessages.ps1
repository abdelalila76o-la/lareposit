<#
.SYNOPSIS
    Audit de messagerie Teams pour un utilisateur spécifique.
    Compte le nombre de messages REÇUS par l'utilisateur sur une période donnée.
    Peut exporter les détails dans un fichier CSV.

.DESCRIPTION
    Ce script utilise le Microsoft Graph PowerShell SDK pour :
    1. Se connecter à Microsoft Graph (Chat.Read.All).
    2. Récupérer tous les chats d'un utilisateur cible via Get-MgUserChat.
    3. Pour chaque chat, récupérer tous les messages via Get-MgUserChatMessage.
    4. Filtrer les messages par date et expéditeur (côté client).
    5. Afficher le nombre total de messages reçus et exporter les détails si demandé.

.PARAMETER TargetUserPrincipalName
    L'UPN de l'utilisateur cible (ex: utilisateur.cible@contoso.com).

.PARAMETER StartDate
    La date de début de l'audit (format: 2025-01-01T00:00:00Z ou DateTime).

.PARAMETER EndDate
    La date de fin de l'audit (format: 2025-12-31T23:59:59Z ou DateTime).

.PARAMETER CsvOutput
    Chemin optionnel pour exporter les détails des messages au format CSV.

.NOTES
    Auteur: Jules
    Date: 2023-10-27
    Mise à jour: Ajout paramètres et CSV export.
    Requis: Permissions 'Chat.Read.All', 'User.Read.All'.
    Exécution: Nécessite des droits d'administrateur pour installer les modules ou consentir aux permissions.
#>
param(
    [Parameter(Mandatory=$true)]
    [string]$TargetUserPrincipalName,

    [Parameter(Mandatory=$true)]
    [DateTime]$StartDate,

    [Parameter(Mandatory=$true)]
    [DateTime]$EndDate,

    [Parameter(Mandatory=$false)]
    [string]$CsvOutput
)

# ==========================================
# 1. CONFIGURATION
# ==========================================

$ErrorActionPreference = "Stop"
$ModuleName = "Microsoft.Graph.Teams"

# Conversion en UTC pour cohérence
$StartDate = $StartDate.ToUniversalTime()
$EndDate = $EndDate.ToUniversalTime()

Write-Host "--------------------------------------------------"
Write-Host "AUDIT MESSAGERIE TEAMS"
Write-Host "Utilisateur Cible : $TargetUserPrincipalName"
Write-Host "Période           : $StartDate à $EndDate"
if ($CsvOutput) { Write-Host "Export CSV        : $CsvOutput" }
Write-Host "--------------------------------------------------"

# ==========================================
# 2. PRÉREQUIS
# ==========================================

Write-Host "Vérification du module '$ModuleName'..." -ForegroundColor Cyan

if (-not (Get-Module -ListAvailable -Name $ModuleName)) {
    Write-Host "Le module '$ModuleName' n'est pas installé. Tentative d'installation..." -ForegroundColor Yellow
    try {
        Install-Module -Name $ModuleName -Force -AllowClobber -Scope CurrentUser -ErrorAction Stop
        Import-Module $ModuleName
        Write-Host "Module '$ModuleName' installé avec succès." -ForegroundColor Green
    }
    catch {
        Write-Error "Impossible d'installer le module '$ModuleName'. Veuillez l'installer manuellement ou exécuter en tant qu'administrateur."
        exit 1
    }
} else {
    Write-Host "Module '$ModuleName' détecté." -ForegroundColor Green
}

# ==========================================
# 3. CONNEXION MICROSOFT GRAPH
# ==========================================

Write-Host "Connexion à Microsoft Graph..." -ForegroundColor Cyan

# Scopes nécessaires
$Scopes = @("Chat.Read.All", "User.Read.All")

try {
    Connect-MgGraph -Scopes $Scopes -ErrorAction Stop
    Write-Host "Connexion réussie." -ForegroundColor Green
}
catch {
    Write-Error "Échec de la connexion à Microsoft Graph : $_"
    exit 1
}

# ==========================================
# 4. RÉSOLUTION DE L'UTILISATEUR
# ==========================================

try {
    $TargetUser = Get-MgUser -UserId $TargetUserPrincipalName -ErrorAction Stop
    $TargetUserId = $TargetUser.Id
    Write-Host "ID utilisateur trouvé : $TargetUserId" -ForegroundColor Gray
}
catch {
    Write-Error "Impossible de trouver l'utilisateur '$TargetUserPrincipalName'. Vérifiez l'UPN."
    Disconnect-MgGraph
    exit 1
}

# ==========================================
# 5. RÉCUPÉRATION DES CHATS
# ==========================================

Write-Host "Récupération de la liste des conversations (Chats)..." -ForegroundColor Cyan

try {
    $Chats = Get-MgUserChat -UserId $TargetUserId -All -ErrorAction Stop
    $ChatCount = $Chats.Count
    Write-Host "$ChatCount conversation(s) trouvée(s)." -ForegroundColor Green
}
catch {
    Write-Error "Erreur lors de la récupération des chats : $_"
    Disconnect-MgGraph
    exit 1
}

# ==========================================
# 6. ITÉRATION ET TRAITEMENT
# ==========================================

$TotalReceivedMessages = 0
$ProcessedChats = 0
$Results = @()

foreach ($Chat in $Chats) {
    $ProcessedChats++
    $ChatId = $Chat.Id

    Write-Progress -Activity "Analyse des conversations" -Status "Traitement du chat $ProcessedChats / $ChatCount" -PercentComplete (($ProcessedChats / $ChatCount) * 100)

    try {
        # Récupération des messages
        $Messages = Get-MgUserChatMessage -UserId $TargetUserId -ChatId $ChatId -All -ErrorAction Stop
    }
    catch {
        Write-Warning "Impossible de lire les messages du chat $ChatId : $_"
        continue
    }

    foreach ($Msg in $Messages) {
        if ($null -eq $Msg.CreatedDateTime) { continue }

        $MsgDate = $Msg.CreatedDateTime.DateTime

        if ($MsgDate -ge $StartDate -and $MsgDate -le $EndDate) {
            $Sender = $Msg.From.User

            # Message reçu (expéditeur connu et != cible)
            if ($null -ne $Sender -and $null -ne $Sender.Id -and $Sender.Id -ne $TargetUserId) {
                $TotalReceivedMessages++

                # Si export CSV demandé, on stocke les détails
                if ($CsvOutput) {
                    $Results += [PSCustomObject]@{
                        Date        = $MsgDate
                        SenderName  = $Sender.DisplayName
                        SenderId    = $Sender.Id
                        ChatId      = $ChatId
                        MessageType = $Msg.MessageType
                        Content     = $Msg.Body.Content # Attention: peut contenir du HTML
                    }
                }
            }
        }
    }
}

# ==========================================
# 7. RÉSULTATS
# ==========================================

Write-Host "`n=================================================="
Write-Host "RÉSULTAT DE L'AUDIT"
Write-Host "=================================================="
Write-Host "Utilisateur : $TargetUserPrincipalName"
Write-Host "Période     : $StartDate à $EndDate"
Write-Host "Total Messages REÇUS : $TotalReceivedMessages" -ForegroundColor Green

if ($CsvOutput) {
    try {
        $Results | Export-Csv -Path $CsvOutput -NoTypeInformation -Encoding UTF8
        Write-Host "Détails exportés vers : $CsvOutput" -ForegroundColor Green
    }
    catch {
        Write-Error "Erreur lors de l'export CSV : $_"
    }
}

Write-Host "=================================================="
