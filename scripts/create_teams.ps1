######################### Set Up #########################
# Line to force strict mode and avoid false manipulation of data
Set-StrictMode -Version latest

# Import Custom modules
$path_module_checks = Join-Path $PSScriptRoot "..\modules\checks.psm1"
$path_module_module_manager = Join-Path $PSScriptRoot "..\modules\module_manager.psm1"
$path_module_teams_users = Join-Path $PSScriptRoot "..\modules\teams_users.psm1"
$path_module_teams_planner = Join-Path $PSScriptRoot "..\modules\teams_planner.psm1"
$path_module_teams_tabs = Join-Path $PSScriptRoot "..\modules\teams_tabs.psm1"

Import-Module $path_module_checks -Force
Import-Module $path_module_module_manager -Force
Import-Module $path_module_teams_users -Force
Import-Module $path_module_teams_planner -Force
Import-Module $path_module_teams_tabs -Force

# Required modules for this script
[string[]]$required_modules = @(
	"Microsoft.Graph.Teams",
	"Microsoft.Graph.Groups",
	"Microsoft.Graph.Users",
	"Microsoft.Graph.Planner",
	"Microsoft.Graph.Files",
	"Microsoft.Graph.Sites"
)

# Look for the missing required modules and install them if needed 
[string[]]$missing_modules = Find-MissingRequiredModules -array_required_modules $required_modules
Install-RequiredModules -array_modules $missing_modules

# TODO: Change to the minimum rights required for this script
# Scopes limit permissions required
[string]$scopes_global = "Directory.ReadWrite.All"
[string]$scopes_group = "Group.ReadWrite.All"
[string]$scopes_teams = "TeamSettings.Read.All", "TeamMember.ReadWriteNonOwnerRole.All", "TeamMember.ReadWrite.All", "ChannelMember.ReadWrite.All"
[string]$scopes_planner = "Tasks.ReadWrite", "DeviceManagementApps.Read.All"
[string]$scopes_files = "Files.ReadWrite.All"
$scopes_all = $scopes_global + " " + $scopes_group + " " + $scopes_teams + " " + $scopes_planner + " " + $scopes_files


######################### Entry point #########################
Clear-Host

# Connection to Microsoft Graph
Connect-MgGraph -Scopes $scopes_all -NoWelcome


######################### Ask Users and Global Options #########################
# Demande la liste des utilisateurs séparés par des virgules
[string]$user_input_raw = Read-Host -Prompt "Enter the emails of the new users (separated by a comma)"

# Sépare les entrées, nettoie les espaces et filtre les entrées vides
[string[]]$users_list = $user_input_raw.Split(',').Trim() | Where-Object { $_ -ne "" }

if ($users_list.Count -eq 0) {
    Write-Host "No users entered. Exiting script..." -ForegroundColor Red
    Disconnect-MgGraph
    Exit 0
}

# Demande unique pour les tâches Obs. (s'appliquera à toute la session)
$addObsTasks = Read-Host -Prompt "Enter [N] if you DO NOT want to add Obs. tasks (Default : Yes)"


######################### Loop through each user #########################
foreach ($current_user_input in $users_list) {
    Write-Host "`n==================================================" -ForegroundColor Magenta
    Write-Host "Processing user: $current_user_input" -ForegroundColor Magenta
    Write-Host "==================================================" -ForegroundColor Magenta

    [PSCustomObject]$mg_user = Find-UserInOrganization -user_email_or_name $current_user_input

    if ($null -eq $mg_user) {
        Write-Host "$current_user_input not found in organization. Skipping..." -ForegroundColor Yellow
        continue # Passe à l'utilisateur suivant de la liste
    }
    
    Write-Host "User: $($mg_user.name) found with email: $($mg_user.email)" -ForegroundColor Cyan

    # Check if a Team with the same display name already exist
    $mg_created_team = Get-MgTeam -Filter "displayName eq '$($mg_user.name)'" -Property "id,description"

    if ($null -ne $($mg_created_team)) {
        Write-Host "Another Team found with the same name '$($mg_user.name)'" -ForegroundColor Red

        # Ask the user if he want to delete the Team (NOT case sensitive)
        [string]$confirm_input = ""
        while ($confirm_input -ne "Y" -and $confirm_input -ne "N") {
            $confirm_input = Read-Host -Prompt "Do you want to recreate the Team '$($mg_user.name)' [Y/N]"
        }
        # Yes => Delete the team with the same display name
        if ($confirm_input -eq "Y") {
            Write-Host "Delete Team '$($mg_user.name)'" -ForegroundColor Yellow
            Remove-MgGroup -GroupId $($mg_created_team.id)
        }
        # No => Skip this user and continue to the next one
        else {
            Write-Host "Skipping user $($mg_user.name)..." -ForegroundColor Yellow
            continue
        }
    }


    ######################### Creation of the Team with Standard Channels #########################
    $request_body_new_team = @{
        "template@odata.bind" = "https://graph.microsoft.com/v1.0/teamsTemplates('standard')"
        visibility = "Private"
        displayName = "$($mg_user.name)"
        description = "$($mg_user.email)"
        # Standard Channels, will be visible by any member of the Team
        channels = @(
            @{
                displayName = "Recherche de stages - emplois"
                isFavoriteByDefault = $true
                description = ""
            }
        )
        # Member settings
        memberSettings = @{
            allowCreateUpdateChannels = $false
            allowDeleteChannels = $false
            allowAddRemoveApps = $false
            allowCreateUpdateRemoveTabs = $false
            allowCreateUpdateRemoveConnectors = $false
        }
    }

    # Discard output to prevent the display of Team data
    $null = New-MgTeam -BodyParameter $request_body_new_team

    $mg_created_team = Wait-ApiResponse -max_sec_wait 30 -api_request {
        Get-MgTeam -Filter "displayName eq '$($mg_user.name)'" -Property "id,description"
    }

    if (-not $mg_created_team) {
        Write-Host "No response received when creating the Team for $($mg_user.name). Skipping..." -ForegroundColor Red
        continue
    }


    ######################### Add Private Channels to the Team #########################
    $request_body_private_channel = @{
        displayName = "Formateurs"
        description = ""
        membershipType = "Private"
    }

    New-MgTeamChannel -TeamId $($mg_created_team.id) -BodyParameter $request_body_private_channel


    # ######################### Add Tabs to Channels #########################
    try {
        $excel_path = Join-Path $PSScriptRoot "..\resources\_Modele_HoraireTeams.xlsx"
        $channel_id = (Get-MgTeamChannel -TeamId $mg_created_team.id | Where-Object { $_.DisplayName -eq "General" }).Id
        
        #$result = Add-ExcelTabToChannel `
        #    -TeamId $mg_created_team.id `
        #    -ChannelId $channel_id `
        #    -ExcelFilePath $excel_path `
        #    -TabName "Horaire"

        #if ($result) {
        #    Write-Host "Excel tab added successfully" -ForegroundColor Green
        #}
    }
    catch {
        Write-Host "Failed to add Excel tab: $_" -ForegroundColor Red
    }


    ######################### Add plans and tasks to the Planner Apps #########################
    # Load the JSON file into a PowerShell object
    $json_file_path = Join-Path $PSScriptRoot "..\resources\planner_obs_data.json"
    $json_file_path_settings = Join-Path $PSScriptRoot "..\resources\planner_obs_settings.json"

    if ($addObsTasks.Trim() -ieq 'N') {
        Write-Host "Tasks skipped"
    } else {
        New-OrifTasks -mg_user $mg_user -mg_team $mg_created_team -bucketsAndTasksJSON $json_file_path -settingsJSON $json_file_path_settings
    }

    ######################### Add Owner and Observator to the Team #########################
    # List of Owners email of the new team
    $list_owners = @(
	"didier.viret@sectioninformatique.ch",
	"christopher.welte@sectioninformatique.ch",
	"raphael.schmutz@sectioninformatique.ch",
	"sven.kohler@sectioninformatique.ch",
	"teresa.valente@sectioninformatique.ch",
	"frederic.schmocker@sectioninformatique.ch",
	"attila.kruezsely@sectioninformatique.ch",
	"lucas.berrio@sectioninformatique.ch",
	"aydarus.abas@sectioninformatique.ch",
	"jonas.fornerod@sectioninformatique.ch"
    )
        
    Add-OwnersToTeam -team_id $($mg_created_team.id) -array_user_email $list_owners
    Add-MembersToTeam -team_id $($mg_created_team.id) -array_user_email $($mg_user.email)

    ######################### Add User to common channel #########################
    #Get common team ID
    $teamAll = Get-MgGroup -Filter "DisplayName eq '[Pomy] Tous'"  
    #add user to the team
    Add-MembersToTeam -team_id $($teamAll.Id) -array_user_email $($mg_user.email)
    
    Write-Host "Successfully processed user: $($mg_user.name)" -ForegroundColor Green
}


######################### End of the script #########################
Disconnect-MgGraph    

Write-Host "`n------------------------------------------" -ForegroundColor Green
Write-Host "End of the script - All users processed" -ForegroundColor Green
Write-Host "------------------------------------------" -ForegroundColor Green

Write-Host "Press any key to continue..."
[console]::ReadKey($false).Key
