<#
.SYNOPSIS
    Audit de messagerie Teams pour un utilisateur spécifique.
    Compte le nombre de messages REÇUS par l'utilisateur sur une période donnée.

.DESCRIPTION
    Ce script utilise le Microsoft Graph PowerShell SDK pour :
    1. Se connecter à Microsoft Graph (Chat.Read.All).
    2. Récupérer tous les chats d'un utilisateur cible via Get-MgUserChat.
    3. Pour chaque chat, récupérer tous les messages via Get-MgUserChatMessage.
    4. Filtrer les messages par date et expéditeur (côté client).
    5. Afficher le nombre total de messages reçus.

.NOTES
    Auteur: Jules
    Date: 2023-10-27
    Requis: Permissions 'Chat.Read.All', 'User.Read.All'.
    Exécution: Nécessite des droits d'administrateur pour installer les modules ou consentir aux permissions.
#>

# ==========================================
# 1. PRÉREQUIS & CONFIGURATION
# ==========================================

# Nom du module requis.
# Note: Les cmdlets 'Get-MgUserChat' et 'Get-MgUserChatMessage' se trouvent dans 'Microsoft.Graph.Teams'.
# Le module 'Microsoft.Graph.Chats' mentionné dans la demande est souvent une référence au namespace SDK,
# mais en PowerShell, c'est 'Microsoft.Graph.Teams' (ou le meta-module 'Microsoft.Graph').
$ModuleName = "Microsoft.Graph.Teams"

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
    # On importe aussi Microsoft.Graph.Users pour récupérer l'ID de l'utilisateur
    if (-not (Get-Module -ListAvailable -Name "Microsoft.Graph.Users")) {
        # Si Microsoft.Graph est installé, Users est inclus, sinon on avertit mais on continue (le script pourrait échouer plus tard)
        Write-Warning "Module 'Microsoft.Graph.Users' manquant, la résolution de l'utilisateur pourrait échouer."
    }
}

# ==========================================
# 2. VARIABLES
# ==========================================

# Modifier ces variables selon vos besoins ou les passer en paramètres si adapté
$TargetUserPrincipalName = "utilisateur.cible@contoso.com"
$StartDateString = "2025-01-01T00:00:00Z"
$EndDateString   = "2025-12-31T23:59:59Z"

# Conversion en objets DateTime pour la comparaison locale
try {
    $StartDate = [DateTime]::Parse($StartDateString).ToUniversalTime()
    $EndDate   = [DateTime]::Parse($EndDateString).ToUniversalTime()
}
catch {
    Write-Error "Erreur de format de date. Utilisez le format ISO 8601 (ex: '2025-01-01T00:00:00Z')."
    exit 1
}

Write-Host "--------------------------------------------------"
Write-Host "AUDIT MESSAGERIE TEAMS"
Write-Host "Utilisateur Cible : $TargetUserPrincipalName"
Write-Host "Période           : $StartDate à $EndDate"
Write-Host "--------------------------------------------------"

# ==========================================
# 3. CONNEXION MICROSOFT GRAPH
# ==========================================

Write-Host "Connexion à Microsoft Graph..." -ForegroundColor Cyan

# Scopes nécessaires :
# Chat.Read.All : Pour lire tous les messages (Application ou Delegated admin)
# User.Read.All : Pour résoudre l'UPN en ID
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

# On récupère l'ID de l'utilisateur cible car les messages contiennent souvent l'ID de l'expéditeur, pas l'UPN.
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

# Get-MgUserChat récupère les chats de l'utilisateur spécifié (/users/{id}/chats).
# C'est la méthode la plus robuste pour obtenir "toutes les conversations auxquelles l'utilisateur a participé".
try {
    # On utilise -All pour la pagination automatique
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
# 6. ITÉRATION ET COMPTAGE
# ==========================================

$TotalReceivedMessages = 0
$ProcessedChats = 0

foreach ($Chat in $Chats) {
    $ProcessedChats++
    $ChatId = $Chat.Id

    # Affichage de progression
    Write-Progress -Activity "Analyse des conversations" -Status "Traitement du chat $ProcessedChats / $ChatCount" -PercentComplete (($ProcessedChats / $ChatCount) * 100)

    # Récupération de TOUS les messages du chat (-All pour pagination)
    # Note: Cela peut être long si l'historique est grand.
    try {
        # On peut optimiser en récupérant seulement les propriétés nécessaires, mais le prompt demande l'intégralité puis filtrage.
        # Attention : Get-MgUserChatMessage peut générer beaucoup de requêtes.
        $Messages = Get-MgUserChatMessage -UserId $TargetUserId -ChatId $ChatId -All -ErrorAction Stop
    }
    catch {
        Write-Warning "Impossible de lire les messages du chat $ChatId : $_"
        continue
    }

    # Filtre côté client
    foreach ($Msg in $Messages) {

        # Vérification de la date
        if ($null -eq $Msg.CreatedDateTime) { continue }

        # Conversion DateTimeOffset vers DateTime pour comparaison
        $MsgDate = $Msg.CreatedDateTime.DateTime

        if ($MsgDate -ge $StartDate -and $MsgDate -le $EndDate) {

            # Vérification de l'expéditeur
            # L'expéditeur est dans $Msg.From.User
            $Sender = $Msg.From.User

            # Si le message est système, $Sender peut être null ou différent.
            # On ne compte que les messages venant d'autres utilisateurs.

            if ($null -ne $Sender -and $null -ne $Sender.Id) {
                if ($Sender.Id -ne $TargetUserId) {
                    # C'est un message reçu (expéditeur != cible)
                    $TotalReceivedMessages++
                }
            }
        }
    }
}

# ==========================================
# 7. RÉSULTAT FINAL
# ==========================================

Write-Host "`n=================================================="
Write-Host "RÉSULTAT DE L'AUDIT"
Write-Host "=================================================="
Write-Host "Utilisateur : $TargetUserPrincipalName"
Write-Host "Période     : $StartDateString à $EndDateString"
Write-Host "Total Messages REÇUS : $TotalReceivedMessages" -ForegroundColor Green
Write-Host "=================================================="
