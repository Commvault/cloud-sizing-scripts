<#  
.SYNOPSIS  
    Azure Cloud Sizing Script - Comprehensive inventory and sizing analysis
.DESCRIPTION  
    Inventories Azure Virtual Machines, Storage Accounts, File Shares, NetApp File Volumes, SQL Databases/Managed Instances, MySQL Servers, PostgreSQL Servers, CosmosDB Accounts, and Azure Kubernetes Service (AKS) clusters across all or specified subscriptions.
    Calculates disk sizes for VMs with SQL Server identification, storage capacity utilization for Storage Accounts, capacity metrics for File Shares, usage metrics for NetApp File Volumes, database storage metrics for SQL, MySQL, PostgreSQL, and CosmosDB resources, and persistent volume information for AKS clusters.
    Generates detailed CSV reports with comprehensive sizing information in multiple units (GB, TB, TiB).
    Includes hierarchical progress tracking and comprehensive logging.
    Outputs timestamped CSV files and creates a ZIP archive of all results.

.PARAMETER Types
    Optional. Restrict inventory to specific resource types.
    Valid values: VM, Storage, FileShare, NetApp, SQL, Cosmos, AKS, CloudConfig.
    CloudConfig discovers all resource types supported by AzureResourceInventoryScript.
    If not specified, all sizing resource types and CloudConfig are inventoried.
    Note: MySQL and PostgreSQL servers are included as part of SQL inventory.
    
.PARAMETER Subscriptions
    Optional. Target specific subscriptions by name or ID.
    Accepts multiple array values or a comma-separated string.
    If not specified, all accessible subscriptions will be processed.
    
.EXAMPLE  
    .\CVAzureCloudSizingScript.ps1  
    # Inventories all sizing and CloudConfig resources in all accessible subscriptions
.EXAMPLE  
    .\CVAzureCloudSizingScript.ps1 -Types VM,Storage,AKS  
    # Inventories VMs, Storage Accounts, and AKS clusters in all subscriptions
.EXAMPLE  
    .\CVAzureCloudSizingScript.ps1 -Types AKS
    # Only inventories Azure Kubernetes Service clusters in all subscriptions
.EXAMPLE  
    .\CVAzureCloudSizingScript.ps1 -Subscriptions "Production","Development"  
    # Inventories all resources in only the Production and Development subscriptions

.EXAMPLE  
    .\CVAzureCloudSizingScript.ps1 -Subscriptions "Dev Test","Production Environment"
    # Inventories all resources in subscriptions with spaces in names (always use quotes for names with spaces)

    # IMPORTANT: If you pass a subscription name that contains spaces WITHOUT quotes, PowerShell will treat the words as separate arguments
    # and the script will not match the subscription. Example of the problem and fixes:
    #   WRONG (will fail / be parsed incorrectly):
    #     .\CVAzureCloudSizingScript.ps1 -Subscriptions Dev Test
    #   CORRECT (use double quotes):
    #     .\CVAzureCloudSizingScript.ps1 -Subscriptions "Dev Test"
    #   ALTERNATIVE (use single quotes):
    #     .\CVAzureCloudSizingScript.ps1 -Subscriptions 'Dev Test'
    # You can also pass multiple quoted names separated by commas:
    #     .\CVAzureCloudSizingScript.ps1 -Subscriptions "Dev Test","Production Environment"

.EXAMPLE  
    .\CVAzureCloudSizingScript.ps1 -Subscriptions Production,Development
    # Inventories all resources in the subscriptions Production and Development (no spaces in names)

.EXAMPLE  
    .\CVAzureCloudSizingScript.ps1 -Types NetApp
    # Only inventories NetApp File volumes in all subscriptions
.EXAMPLE  
    .\CVAzureCloudSizingScript.ps1 -Types VM,Storage,NetApp -Subscriptions Production  
    # Inventories VMs, Storage Accounts, and NetApp File Volumes in only the Production subscription

.EXAMPLE  
    .\CVAzureCloudSizingScript.ps1 -Types Cosmos -Subscriptions "Development","Staging"  
    # Only inventories CosmosDB accounts in the Development and Staging subscriptions

.EXAMPLE  
    .\CVAzureCloudSizingScript.ps1 -Subscriptions xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
    # Inventories all resources in the subscription with the specified Subscription ID

.EXAMPLE
    .\CVAzureCloudSizingScript.ps1 -Types CloudConfig
    # Discovers all supported general ARM resource types and writes per-type CSV files

.EXAMPLE
    PowerShell.exe -ExecutionPolicy Bypass -File .\CVAzureCloudSizingScript.ps1 -Types CloudConfig -Subscriptions "ARS-staging,ax-dev-testing-01"
    # Runs CloudConfig discovery for the two named subscriptions

.OUTPUTS
    Creates timestamped output directory with the following files:
    - azure_vm_info_YYYY-MM-DD_HHMMSS.csv - VM inventory with disk sizing
    - azure_storage_accounts_info_YYYY-MM-DD_HHMMSS.csv - Storage Account inventory with capacity metrics
    - azure_file_shares_info_YYYY-MM-DD_HHMMSS.csv - File Share inventory with capacity metrics
    - azure_netapp_volumes_info_YYYY-MM-DD_HHMMSS.csv - NetApp Files volume inventory with capacity metrics
    - azure_sql_managed_instances_YYYY-MM-DD_HHMMSS.csv - SQL Managed Instances inventory
    - azure_sql_databases_inventory_YYYY-MM-DD_HHMMSS.csv - SQL Databases inventory  
    - azure_mysql_servers_YYYY-MM-DD_HHMMSS.csv - MySQL Servers inventory (included with SQL inventory)
    - azure_postgresql_servers_YYYY-MM-DD_HHMMSS.csv - PostgreSQL Servers inventory (included with SQL inventory)
    - azure_cosmosdb_accounts_YYYY-MM-DD_HHMMSS.csv - CosmosDB Accounts inventory with storage metrics
    - azure_aks_clusters_YYYY-MM-DD_HHMMSS.csv - AKS Clusters inventory with node and storage information
    - azure_aks_persistent_volumes_YYYY-MM-DD_HHMMSS.csv - AKS Persistent Volumes inventory
    - azure_aks_persistent_volume_claims_YYYY-MM-DD_HHMMSS.csv - AKS Persistent Volume Claims inventory
    - azure_cloudconfig_<ResourceType>_YYYY-MM-DD_HHMMSS.csv - CloudConfig resource details, one CSV per resource type
    - azure_inventory_summary_YYYY-MM-DD_HHMMSS.csv - Comprehensive summary with regional breakdowns
    - azure_sizing_script_output_YYYY-MM-DD_HHMMSS.log - Complete execution log
    - azure_sizing_YYYY-MM-DD_HHMMSS.zip - ZIP archive containing all output files
    
.NOTES
    Required Azure PowerShell modules (installed automatically based on selected resource types):
    - Az.Accounts (always required for authentication)
    - Az.Compute (for VM sizing)
    - Az.Storage (for Storage Accounts and File Shares)
    - Az.Monitor (for performance metrics)
    - Az.Resources (for resource group, subscription, and CloudConfig resource discovery)
    - Az.NetAppFiles (for NetApp Volumes)
    - Az.CosmosDB (for CosmosDB accounts)
    - Az.Sql (for Azure SQL databases and servers)
    - Az.MySql (for MySQL servers)
    - Az.PostgreSql (for PostgreSQL servers)
    - Az.Aks (for AKS clusters)
    - Az.SqlVirtualMachine (for SQL Server VM identification)
    
    Script must be run by a user with appropriate Azure permissions to read VMs, Storage Accounts, File Shares, NetApp Volumes, SQL resources, CosmosDB accounts, MySQL servers, PostgreSQL servers, and AKS clusters
    CloudConfig resource discovery requires read access to the selected subscriptions. Permission failures are logged as warnings per resource type and do not stop the remaining CloudConfig scans.
    VM disk sizing includes both OS disks and data disks with error handling for inaccessible disks
    Storage Account, File Share, NetApp Files, CosmosDB, MySQL, and PostgreSQL metrics are retrieved from Azure Monitor for the last 1 hour
    
    AKS (Azure Kubernetes Service) REQUIREMENTS:
    
    KUBECTL REQUIREMENT:
    - kubectl command-line tool is REQUIRED for AKS persistent volume analysis
    - The script will automatically attempt to install kubectl if not found using:
      1. Azure CLI (az aks install-cli) - preferred method in Azure Cloud Shell
      2. Direct download from official Kubernetes releases if Azure CLI unavailable
    - kubectl installation is validated at script startup when AKS resource type is selected
    - If kubectl cannot be installed, AKS functionality will be limited to basic cluster information only
    
    AZURE PERMISSIONS REQUIRED FOR AKS:
    - Azure RBAC should be enabled on target AKS clusters (recommended configuration)
    - Azure Kubernetes Service Cluster User role on target AKS clusters
    - Azure Kubernetes Service RBAC Reader role on target AKS clusters  
    - Reader role on the subscription/resource group containing AKS clusters
    - Network Contributor role may be required for some AKS network configurations
    
    KUBERNETES RBAC REQUIREMENTS:
    - AKS clusters should have Azure RBAC integration enabled (recommended)
    - With Azure RBAC enabled, the Azure roles above provide the necessary Kubernetes permissions
    - Required Kubernetes permissions: read access to persistentvolumes, persistentvolumeclaims, storageclasses, and nodes
    - Since the script uses Azure credentials (az aks get-credentials), Azure RBAC roles determine access permissions
    
    NOTE: If insufficient permissions, kubectl commands will fail and AKS storage data collection will be incomplete.
    
    AKS CONNECTIVITY REQUIREMENTS:
    - Script must be able to connect to AKS cluster API servers
    - AKS clusters must be accessible from the execution environment
    - For private clusters, script must run from within the same virtual network or with proper connectivity
    - kubectl context will be automatically configured using 'az aks get-credentials' for each cluster
    
    AZURE CLOUD SHELL ADVANTAGES FOR AKS:
    - kubectl is pre-installed and maintained
    - Automatic Azure authentication integration
    - No firewall/connectivity issues with AKS clusters
    - Seamless integration with Azure CLI for cluster access
    
    AKS DATA COLLECTED:
    - Basic cluster information (name, location, version, node pools)
    - Persistent Volume (PV) inventory with storage class, capacity, and status
    - Persistent Volume Claim (PVC) inventory with requested storage and binding status
    - Storage class information and provisioner details
    - Regional and subscription-level AKS storage summaries
    
    NOTE: All Azure Monitor metrics collected use Maximum aggregation over a 1-hour time period to capture current resource utilization values efficiently.
    
    IMPORTANT: If Azure Monitor metrics are reported inaccurately or are not available for certain resources, there may be discrepancies between the reported values in this script and actual resource utilization.
    This can occur due to Azure Monitor data delays, resource configuration issues, or temporary service interruptions.
    
    SETUP INSTRUCTIONS FOR AZURE CLOUD SHELL (Recommended):

    1. Learn about Azure Cloud Shell:
       Visit: https://docs.microsoft.com/en-us/azure/cloud-shell/overview

    2. Verify Azure permissions:
       Ensure your Azure AD account has "Reader" role on target subscriptions
       Additional "Reader and Data Access" role may be needed for storage metrics
       For AKS: "Azure Kubernetes Service Cluster User" role required on AKS clusters

    3. Access Azure Cloud Shell:
       - Login to Azure Portal with verified account
       - Open Azure Cloud Shell (PowerShell mode)

    4. Upload this script:
       Use the Cloud Shell file upload feature to upload CVAzureCloudSizingScript.ps1

    5. Run the script:
       ./CVAzureCloudSizingScript.ps1
       ./CVAzureCloudSizingScript.ps1 -Types VM,Storage
       ./CVAzureCloudSizingScript.ps1 -Types AKS  # AKS-only inventory
       ./CVAzureCloudSizingScript.ps1 -Subscriptions "Production","Development"
       ./CVAzureCloudSizingScript.ps1 -Subscriptions Production,Development -Types VM,Storage

    SETUP INSTRUCTIONS FOR LOCAL SYSTEM:

    1. Install PowerShell 7:
       Download from: https://github.com/PowerShell/PowerShell/releases

    2. Install required Azure PowerShell modules:
       Install-Module Az.Accounts,Az.Compute,Az.Storage,Az.Monitor,Az.Resources,Az.NetAppFiles,Az.CosmosDB,Az.Sql,Az.MySql,Az.PostgreSql,Az.Aks,Az.SqlVirtualMachine -Force

    3. For AKS functionality - Install kubectl:
       Windows: choco install kubernetes-cli  OR  winget install Kubernetes.kubectl
       macOS: brew install kubectl
       Linux: curl -LO "https://dl.k8s.io/release/$(curl -L -s https://dl.k8s.io/release/stable.txt)/bin/linux/amd64/kubectl"
              chmod +x kubectl && sudo mv kubectl /usr/local/bin/
       Note: Script will attempt automatic installation if kubectl is not found

    4. Verify Azure permissions:
       Ensure your Azure AD account has "Reader" role on target subscriptions
       For AKS: "Azure Kubernetes Service Cluster User" role required on AKS clusters

    5. Connect to Azure:
       Connect-AzAccount

    6. Run the script:
       .\CVAzureCloudSizingScript.ps1
       .\CVAzureCloudSizingScript.ps1 -Types VM
       .\CVAzureCloudSizingScript.ps1 -Types AKS  # AKS-only inventory
       .\CVAzureCloudSizingScript.ps1 -Subscriptions "MySubscription"
#>  
  
param(  
    [string[]]$Types, # Choices: VM, Storage, FileShare, NetApp, SQL, Cosmos, AKS  
    [string[]]$Subscriptions # Subscription names or IDs to target (if not specified, all subscriptions will be processed)
)  

# AKS Helper Functions
function Test-KubectlAvailable {
    try {
        $null = Get-Command kubectl -ErrorAction Stop
        return $true
    } catch {
        return $false
    }
}

function Install-Kubectl {
    Write-Host "kubectl not found, attempting to install..." -ForegroundColor Yellow
    
    # Check if we're in Azure Cloud Shell (preferred method)
    if ($env:ACC_CLOUD -eq 'Azure' -or $env:AZUREPS_HOST_ENVIRONMENT -like '*CloudShell*') {
        Write-Host "Detected Azure Cloud Shell environment" -ForegroundColor Cyan
        
        # In Azure Cloud Shell, kubectl should already be available, but if not, use az CLI
        try {
            Write-Host "Installing kubectl via Azure CLI..." -ForegroundColor Cyan
            $result = az aks install-cli --only-show-errors 2>$null
            if ($LASTEXITCODE -eq 0) {
                Write-Host "kubectl installed successfully via Azure CLI" -ForegroundColor Green
                return $true
            }
        } catch {
            Write-Verbose "Azure CLI kubectl installation failed: $($_.Exception.Message)"
        }
    }
    
    # Fallback to direct download for non-Cloud Shell environments
    try {
        # Get the latest stable version, fallback to v1.28.0 if unavailable
        $kubectlVersion = "v1.28.0"  # Default fallback
        try {
            $latestVersion = Invoke-RestMethod -Uri "https://dl.k8s.io/release/stable.txt" -UseBasicParsing -TimeoutSec 10
            if ($latestVersion) {
                $kubectlVersion = $latestVersion.Trim()
            }
        } catch {
            Write-Verbose "Could not get latest version, using fallback: $kubectlVersion"
        }
        
        Write-Host "Installing kubectl via direct download..." -ForegroundColor Cyan
        if ($IsWindows -or $env:OS -eq 'Windows_NT') {
            # Windows installation
            $kubectlUrl = "https://dl.k8s.io/release/$kubectlVersion/bin/windows/amd64/kubectl.exe"
            $kubectlPath = Join-Path $env:TEMP "kubectl.exe"
            Invoke-WebRequest -Uri $kubectlUrl -OutFile $kubectlPath -UseBasicParsing -TimeoutSec 30
            
            # Add to PATH for current session
            $env:PATH = "$env:TEMP;$env:PATH"
            Write-Host "kubectl $kubectlVersion installed to $kubectlPath" -ForegroundColor Green
            return $true
        } else {
            # Linux/macOS installation
            $kubectlPath = "/tmp/kubectl"
            $kubectlUrl = "https://dl.k8s.io/release/$kubectlVersion/bin/linux/amd64/kubectl"
            Invoke-WebRequest -Uri $kubectlUrl -OutFile $kubectlPath -UseBasicParsing -TimeoutSec 30
            chmod +x $kubectlPath
            
            # Add to PATH for current session
            $env:PATH = "/tmp:$env:PATH"
            Write-Host "kubectl $kubectlVersion installed to $kubectlPath" -ForegroundColor Green
            return $true
        }
    } catch {
        Write-Warning "Failed to install kubectl: $($_.Exception.Message)"
        Write-Host "In Azure Cloud Shell, kubectl should be pre-installed. Try running: az aks install-cli" -ForegroundColor Yellow
        return $false
    }
}

function Convert-KubernetesQuantity {
    param([string]$Quantity)
    
    if (-not $Quantity) { return 0 }
    
    # Handle different Kubernetes quantity formats
    if ($Quantity -match '^(\d+\.?\d*)([KMGTPE]i?)?$') {
        $value = [double]$Matches[1]
        $unit = $Matches[2]
        
        switch ($unit) {
            'Ki' { return $value * 1024 }
            'Mi' { return $value * 1024 * 1024 }
            'Gi' { return $value * 1024 * 1024 * 1024 }
            'Ti' { return $value * 1024 * 1024 * 1024 * 1024 }
            'Pi' { return $value * 1024 * 1024 * 1024 * 1024 * 1024 }
            'Ei' { return $value * 1024 * 1024 * 1024 * 1024 * 1024 * 1024 }
            'K' { return $value * 1000 }
            'M' { return $value * 1000 * 1000 }
            'G' { return $value * 1000 * 1000 * 1000 }
            'T' { return $value * 1000 * 1000 * 1000 * 1000 }
            'P' { return $value * 1000 * 1000 * 1000 * 1000 * 1000 }
            'E' { return $value * 1000 * 1000 * 1000 * 1000 * 1000 * 1000 }
            default { return $value }
        }
    } elseif ($Quantity -match '^(\d+)$') {
        return [double]$Matches[1]
    }
    
    return 0
}

function Get-AKSPersistentVolumeInfo {
    param(
        [Parameter(Mandatory=$true)]
        [string]$ClusterName,
        [Parameter(Mandatory=$true)]
        [string]$ResourceGroupName,
        [Parameter(Mandatory=$true)]
        [string]$SubscriptionId
    )
    
    $pvInfo = @{
        PersistentVolumes = @()
        PersistentVolumeClaims = @()
        TotalCapacityGB = 0
        TotalVolumeCount = 0
        TotalPVCCount = 0
        AccessError = $null
    }
    
    try {
        # Get AKS cluster credentials using PowerShell cmdlet
        Write-Verbose "Getting credentials for AKS cluster $ClusterName"
        Import-AzAksCredential -ResourceGroupName $ResourceGroupName -Name $ClusterName -SubscriptionId $SubscriptionId -Force -ErrorAction Stop
        
        # Test kubectl access with a simple command first
        Write-Verbose "Testing kubectl access for cluster $ClusterName"
        $testResult = kubectl get nodes --request-timeout=10s 2>&1
        
        if ($LASTEXITCODE -ne 0) {
            $errorMessage = "Failed to access AKS cluster $ClusterName with kubectl. This requires proper Azure Kubernetes Service permissions (Cluster User Role or higher). Error: $testResult"
            Write-Warning $errorMessage
            $pvInfo.AccessError = $errorMessage
            return $pvInfo
        }
        
        # Get Persistent Volumes
        Write-Verbose "Getting Persistent Volumes for cluster $ClusterName"
        $pvJson = kubectl get pv -o json --request-timeout=30s 2>&1
        
        if ($LASTEXITCODE -ne 0) {
            $errorMessage = "Failed to get persistent volumes from cluster $ClusterName. Error: $pvJson"
            Write-Warning $errorMessage
            $pvInfo.AccessError = $errorMessage
            return $pvInfo
        }
        
        if ($pvJson) {
            try {
                $pvData = $pvJson | ConvertFrom-Json
                
                foreach ($pv in $pvData.items) {
                    if (-not $pv.metadata.name) { continue }
                    
                    $capacityBytes = 0
                    if ($pv.spec.capacity.storage) {
                        $capacityBytes = Convert-KubernetesQuantity -Quantity $pv.spec.capacity.storage
                    }
                    
                    $capacityGB = [math]::Round($capacityBytes / 1GB, 4)
                    $pvInfo.TotalCapacityGB += $capacityGB
                    $pvInfo.TotalVolumeCount++
                    
                    $AKSVolume = [PSCustomObject]@{
                        ClusterName = $ClusterName
                        ResourceGroup = $ResourceGroupName
                        Subscription = (Get-AzContext).Subscription.Name
                        PVName = $pv.metadata.name
                        StorageClass = $pv.spec.storageClassName
                        CapacityBytes = [int64]$capacityBytes
                        CapacityGB = $capacityGB
                        AccessModes = ($pv.spec.accessModes -join ', ')
                        ReclaimPolicy = $pv.spec.persistentVolumeReclaimPolicy
                        Status = $pv.status.phase
                        VolumeMode = $pv.spec.volumeMode
                        ClaimNamespace = $pv.spec.claimRef.namespace
                        ClaimName = $pv.spec.claimRef.name
                        CreationTimestamp = $pv.metadata.creationTimestamp
                    }
                    
                    $pvInfo.PersistentVolumes += $AKSVolume
                }
                
                Write-Verbose "Found $($pvData.items.Count) Persistent Volumes in cluster $ClusterName"
            } catch {
                $errorMessage = "Failed to parse PV JSON for cluster $ClusterName`: $($_.Exception.Message)"
                Write-Warning $errorMessage
                $pvInfo.AccessError = $errorMessage
                return $pvInfo
            }
        }
        
        # Get Persistent Volume Claims
        Write-Verbose "Getting Persistent Volume Claims for cluster $ClusterName"
        $pvcJson = kubectl get pvc -A -o json --request-timeout=30s 2>&1
        
        if ($LASTEXITCODE -ne 0) {
            $errorMessage = "Failed to get persistent volume claims from cluster $ClusterName. Error: $pvcJson"
            Write-Warning $errorMessage
            $pvInfo.AccessError = $errorMessage
            return $pvInfo
        }
        
        if ($pvcJson) {
            try {
                $pvcData = $pvcJson | ConvertFrom-Json
                
                foreach ($pvc in $pvcData.items) {
                    if (-not $pvc.metadata.name) { continue }
                    
                    $requestedBytes = 0
                    $capacityBytes = 0
                    
                    if ($pvc.spec.resources.requests.storage) {
                        $requestedBytes = Convert-KubernetesQuantity -Quantity $pvc.spec.resources.requests.storage
                    }
                    
                    if ($pvc.status.capacity.storage) {
                        $capacityBytes = Convert-KubernetesQuantity -Quantity $pvc.status.capacity.storage
                    }
                    
                    $requestedGB = [math]::Round($requestedBytes / 1GB, 4)
                    $capacityGB = [math]::Round($capacityBytes / 1GB, 4)
                    
                    $AKSPVC = [PSCustomObject]@{
                        ClusterName = $ClusterName
                        ResourceGroup = $ResourceGroupName
                        Subscription = (Get-AzContext).Subscription.Name
                        Namespace = $pvc.metadata.namespace
                        PVCName = $pvc.metadata.name
                        StorageClass = $pvc.spec.storageClassName
                        RequestedBytes = [int64]$requestedBytes
                        RequestedGB = $requestedGB
                        CapacityBytes = [int64]$capacityBytes
                        CapacityGB = $capacityGB
                        AccessModes = ($pvc.spec.accessModes -join ', ')
                        Status = $pvc.status.phase
                        VolumeMode = $pvc.spec.volumeMode
                        VolumeName = $pvc.spec.volumeName
                        CreationTimestamp = $pvc.metadata.creationTimestamp
                    }
                    
                    $pvInfo.PersistentVolumeClaims += $AKSPVC
                    $pvInfo.TotalPVCCount++
                }
                
                Write-Verbose "Found $($pvcData.items.Count) Persistent Volume Claims in cluster $ClusterName"
            } catch {
                $errorMessage = "Failed to parse PVC JSON for cluster $ClusterName`: $($_.Exception.Message)"
                Write-Warning $errorMessage
                $pvInfo.AccessError = $errorMessage
                return $pvInfo
            }
        }
        
    } catch {
        $errorMessage = "Error accessing AKS cluster $ClusterName. This requires proper Azure Kubernetes Service permissions: $($_.Exception.Message)"
        Write-Warning $errorMessage
        $pvInfo.AccessError = $errorMessage
    }
    
    return $pvInfo
}  

# Set culture to en-US for consistent date and time formatting
$CurrentCulture = [System.Globalization.CultureInfo]::CurrentCulture
[System.Threading.Thread]::CurrentThread.CurrentCulture = 'en-US'
[System.Threading.Thread]::CurrentThread.CurrentUICulture = 'en-US'
  
# Resource type mapping  
$ResourceTypeMap = @{  
    "VM"         = "VMs"  
    "STORAGE"    = "StorageAccounts"
    "FILESHARE"  = "FileShares"
    "NETAPP"     = "NetAppVolumes"
    "SQL"        = "SqlInventory"
    "COSMOS"     = "CosmosDBs"
    "AKS"        = "AKSClusters"
    "CLOUDCONFIG" = "CloudConfigResources"
}  

$CloudConfigResourceDefinitions = @(
    [pscustomobject]@{ Name = 'AppConfiguration'; ResourceTypes = @('Microsoft.AppConfiguration/configurationStores') }
    [pscustomobject]@{ Name = 'AppService'; ResourceTypes = @('Microsoft.Web/sites') }
    [pscustomobject]@{ Name = 'ApplicationGateway'; ResourceTypes = @('Microsoft.Network/applicationGateways') }
    [pscustomobject]@{ Name = 'AzureCosmosDocumentDbClusters'; ResourceTypes = @('Microsoft.DocumentDB/mongoClusters') }
    [pscustomobject]@{ Name = 'AzureFrontDoor'; ResourceTypes = @('Microsoft.Cdn/profiles') }
    [pscustomobject]@{ Name = 'CassandraManagedInstance'; ResourceTypes = @('Microsoft.DocumentDB/cassandraClusters') }
    [pscustomobject]@{ Name = 'ContainerRegistry'; ResourceTypes = @('Microsoft.ContainerRegistry/registries') }
    [pscustomobject]@{ Name = 'CosmosDbAccount'; ResourceTypes = @('Microsoft.DocumentDB/databaseAccounts') }
    [pscustomobject]@{ Name = 'CosmosDbPostgresCluster'; ResourceTypes = @('Microsoft.DBforPostgreSQL/serverGroupsv2') }
    [pscustomobject]@{ Name = 'CosmosDbTable'; ResourceTypes = @('Microsoft.DocumentDB/databaseAccounts/tables') }
    [pscustomobject]@{ Name = 'Cosmosdbfleet'; ResourceTypes = @('Microsoft.DocumentDB/fleets') }
    [pscustomobject]@{ Name = 'DataFactory'; ResourceTypes = @('Microsoft.DataFactory/factories') }
    [pscustomobject]@{ Name = 'EventGridDomain'; ResourceTypes = @('Microsoft.EventGrid/domains') }
    [pscustomobject]@{ Name = 'FileShare'; ResourceTypes = @('Microsoft.FileShares/fileShares') }
    [pscustomobject]@{ Name = 'Firewall'; ResourceTypes = @('Microsoft.Network/azureFirewalls') }
    [pscustomobject]@{ Name = 'FunctionApp'; ResourceTypes = @('Microsoft.Web/sites') }
    [pscustomobject]@{ Name = 'KeyVault'; ResourceTypes = @('Microsoft.KeyVault/vaults') }
    [pscustomobject]@{ Name = 'LoadBalancer'; ResourceTypes = @('Microsoft.Network/loadBalancers') }
    [pscustomobject]@{ Name = 'LocalNetworkGateway'; ResourceTypes = @('Microsoft.Network/localNetworkGateways') }
    [pscustomobject]@{ Name = 'ManagedClusters'; ResourceTypes = @('Microsoft.ContainerService/managedClusters') }
    [pscustomobject]@{ Name = 'MysqlFlexibleServer'; ResourceTypes = @('Microsoft.DBforMySQL/flexibleServers') }
    [pscustomobject]@{ Name = 'NatGateway'; ResourceTypes = @('Microsoft.Network/natGateways') }
    [pscustomobject]@{ Name = 'PgsqlFlexibleServer'; ResourceTypes = @('Microsoft.DBforPostgreSQL/flexibleServers') }
    [pscustomobject]@{ Name = 'PublicIpAddress'; ResourceTypes = @('Microsoft.Network/publicIPAddresses') }
    [pscustomobject]@{ Name = 'RedisCache'; ResourceTypes = @('Microsoft.Cache/Redis') }
    [pscustomobject]@{ Name = 'Relay'; ResourceTypes = @('Microsoft.Relay/namespaces') }
    [pscustomobject]@{ Name = 'ServiceBus'; ResourceTypes = @('Microsoft.ServiceBus/namespaces') }
    [pscustomobject]@{ Name = 'SignalR'; ResourceTypes = @('Microsoft.SignalRService/SignalR') }
    [pscustomobject]@{ Name = 'SqlElasticPool'; ResourceTypes = @('Microsoft.Sql/servers/elasticPools') }
    [pscustomobject]@{ Name = 'SqlManagedInstance'; ResourceTypes = @('Microsoft.Sql/managedInstances') }
    [pscustomobject]@{ Name = 'SqlManagedInstancePool'; ResourceTypes = @('Microsoft.Sql/instancePools') }
    [pscustomobject]@{ Name = 'SqlServer'; ResourceTypes = @('Microsoft.Sql/servers') }
    [pscustomobject]@{ Name = 'TrafficManagerProfile'; ResourceTypes = @('Microsoft.Network/trafficManagerProfiles') }
    [pscustomobject]@{ Name = 'VirtualNetwork'; ResourceTypes = @('Microsoft.Network/virtualNetworks') }
    [pscustomobject]@{ Name = 'VirtualNetworkGateway'; ResourceTypes = @('Microsoft.Network/virtualNetworkGateways') }
    [pscustomobject]@{ Name = 'WebPubSub'; ResourceTypes = @('Microsoft.SignalRService/WebPubSub') }
    [pscustomobject]@{ Name = 'StorageAccount'; ResourceTypes = @('Microsoft.Storage/storageAccounts') }
    [pscustomobject]@{ Name = 'ManagedRedis'; ResourceTypes = @('Microsoft.Cache/redisEnterprise') }
    [pscustomobject]@{ Name = 'DiskAccess'; ResourceTypes = @('Microsoft.Compute/diskAccesses') }
    [pscustomobject]@{ Name = 'DiskEncryptionSet'; ResourceTypes = @('Microsoft.Compute/diskEncryptionSets') }
)
  
# Normalize types  
if ($Types) {  
    $Types = $Types | ForEach-Object { $_.Trim().ToUpper() }  
    $Selected = @{}  
    $invalidTypes = @()
    foreach ($t in $Types) {  
        if ($ResourceTypeMap.ContainsKey($t)) { 
            $Selected[$t] = $true 
        } else {
            $invalidTypes += $t
        }
    }  
    if ($invalidTypes.Count -gt 0) {
        Write-Host "Invalid type(s) specified: $($invalidTypes -join ', '). Valid types are: VM, Storage, FileShare, NetApp, SQL, Cosmos, AKS, CloudConfig" -ForegroundColor Red
    }
    if ($Selected.Count -eq 0) {  
        Write-Host "No valid -Types specified. Use: VM, Storage, FileShare, NetApp, SQL, Cosmos, AKS, CloudConfig" -ForegroundColor Red
        exit 1  
    }  
} else {  
    $Selected = @{}  
    $ResourceTypeMap.Keys | ForEach-Object { $Selected[$_] = $true }
}

# Early kubectl availability check if AKS is selected
if ($Selected.AKS) {
    Write-Host "AKS resource type selected - checking kubectl availability..." -ForegroundColor Cyan
    
    if (-not (Test-KubectlAvailable)) {
        Write-Host "kubectl not found, attempting installation..." -ForegroundColor Yellow
        if (-not (Install-Kubectl)) {
            Write-Warning "kubectl is not available and could not be installed."
            Write-Warning "AKS persistent volume information will be limited to basic cluster details only."
            Write-Host "To get full AKS storage information, please ensure kubectl is available." -ForegroundColor Yellow
        } else {
            Write-Host "kubectl is now available for AKS operations" -ForegroundColor Green
        }
    } else {
        Write-Host "kubectl is available for AKS operations" -ForegroundColor Green
    }
}  
  
# Output Directory and Logging
$dateStr = Get-Date -Format "yyyy-MM-dd_HHmmss"  
$outdir = Join-Path -Path $PWD -ChildPath ("az-inv-" + $dateStr)  
New-Item -ItemType Directory -Force -Path $outdir | Out-Null

# Create comprehensive log file that captures everything
$logFile = Join-Path $outdir "azure_sizing_script_output_$dateStr.log"

# Start transcript to capture everything to log file
Start-Transcript -Path $logFile -Append

# Log script start and parameters
Write-Host "=== Azure Resource Inventory Started ===" -ForegroundColor Green
Write-Host "Script Parameters:" -ForegroundColor Green
if ($Types) { Write-Host "  Types: $($Types -join ', ')" -ForegroundColor Green }
if ($Subscriptions) { Write-Host "  Subscriptions: $($Subscriptions -join ', ')" -ForegroundColor Green }

# Helper function to determine if a storage account supports Azure Files
function Get-AzureFileSAs {
    param (
        [Parameter(Mandatory=$true)]
        [PSObject]$StorageAccount
    )

    return ($StorageAccount.Kind -in @('StorageV2', 'Storage') -and 
              $StorageAccount.Sku.Name -notin @('Premium_LRS', 'Premium_ZRS')) -or
              ($StorageAccount.Kind -eq 'FileStorage' -and 
              $StorageAccount.Sku.Name -in @('Premium_LRS', 'Premium_ZRS'))
}

if ($BlobLimit -gt 0) { Write-Host "  BlobLimit: $BlobLimit" -ForegroundColor Green }  
  
# Define module requirements for each resource type
$ResourceTypeModules = @{
    VM = @('Az.Accounts', 'Az.Compute', 'Az.SqlVirtualMachine')
    STORAGE = @('Az.Accounts', 'Az.Storage', 'Az.Monitor')
    FILESHARE = @('Az.Accounts', 'Az.Storage')
    NETAPP = @('Az.Accounts', 'Az.NetAppFiles', 'Az.Monitor', 'Az.Resources')
    SQL = @('Az.Accounts', 'Az.Sql', 'Az.MySql', 'Az.PostgreSql', 'Az.Monitor')
    COSMOS = @('Az.Accounts', 'Az.CosmosDB', 'Az.Monitor')
    AKS = @('Az.Accounts', 'Az.Aks', 'Az.Resources')
    CLOUDCONFIG = @('Az.Accounts', 'Az.Resources')
}

# Load modules  
$modules = @(  
    'Az.Accounts','Az.Compute','Az.Storage','Az.Monitor','Az.Resources','Az.NetAppFiles','Az.CosmosDB','Az.Sql','Az.MySql','Az.PostgreSql','Az.Aks','Az.SqlVirtualMachine'  
)  
foreach ($m in $modules) {  
    try { Import-Module $m -ErrorAction Stop } catch { Write-Warning "Could not load $m" }  
}  
  
# Subscription discovery  
$allSubs = Get-AzSubscription  
if ($allSubs -isnot [array]) { $allSubs = @($allSubs) }  

# Filter subscriptions if specified
if ($Subscriptions) {
    $subscriptionFilters = @(
        $Subscriptions |
            ForEach-Object { $_ -split ',' } |
            ForEach-Object { $_.Trim() } |
            Where-Object { -not [string]::IsNullOrWhiteSpace($_) } |
            Select-Object -Unique
    )
    if ($subscriptionFilters.Count -eq 0) {
        Write-Error "No non-empty subscription names or IDs were provided."
        exit 1
    }

    Write-Host "Filtering subscriptions based on provided list..." -ForegroundColor Yellow
    $subs = @()
    $notFoundSubs = @()
    
    foreach ($subFilter in $subscriptionFilters) {
        $cleanSubFilter = $subFilter
        
        # Try exact match first (case-insensitive for names)
        $matchedSubs = $allSubs | Where-Object { 
            $_.Name.Trim() -eq $cleanSubFilter -or 
            $_.Id -eq $cleanSubFilter -or 
            $_.SubscriptionId -eq $cleanSubFilter 
        }
        
        # If no exact match, try case-insensitive name match
        if (-not $matchedSubs) {
            $matchedSubs = $allSubs | Where-Object { 
                $_.Name.Trim() -ieq $cleanSubFilter
            }
        }
        
        if ($matchedSubs) {
            $subs += $matchedSubs
            Write-Host "Found subscription: '$($matchedSubs.Name)' (ID: $($matchedSubs.Id))" -ForegroundColor Green
        } else {
            $notFoundSubs += $cleanSubFilter
            Write-Warning "Subscription '$cleanSubFilter' not found or not accessible"
        }
    }
    
    # Show available subscriptions if some weren't found
    if ($notFoundSubs.Count -gt 0) {
        Write-Host "`nAvailable subscriptions:" -ForegroundColor Yellow
        $allSubs | ForEach-Object { Write-Host "  - '$($_.Name)' (ID: $($_.Id))" -ForegroundColor Cyan }
    }
    
    if ($subs.Count -eq 0) {
        Write-Error "No valid subscriptions found from the provided list. Exiting."
        exit 1
    }
} else {
    Write-Host "No subscription filter specified, targeting all accessible subscriptions..." -ForegroundColor Yellow
    $subs = $allSubs
}

Write-Host "Targeting $($subs.Count) subscriptions: $($subs.Name -join ', ')" -ForegroundColor Green  

# Global output arrays for all resources
$VMs = @()  
$StorageAccounts = @()  
$FileShares = @()  
$NetAppVolumes = @()  
# Renamed SQL collections to reduce similarity with original source
$SqlInstancesInventory = @()
$SqlDbInventory = @()
$SqlMIDbInventory = @()
$CosmosDBs = @()
$MySQLServers = @()
$PostgreSQLServers = @()
$AKSClusters = @()
$AKSPersistentVolumes = @()
$AKSPersistentVolumeClaims = @()
$CloudConfigResources = @()

# Process each subscription sequentially
$subIdx = 0
foreach ($sub in $subs) {  
    $subIdx++
    Write-Progress -Id 1 -Activity "Processing Azure Subscriptions" -Status "Subscription $subIdx of $($subs.Count): $($sub.Name)" -PercentComplete (($subIdx / $subs.Count) * 100)

    $ErrorActionPreference = "Stop"
    Set-AzContext -SubscriptionId $sub.Id | Out-Null
  
    if ($Selected.CLOUDCONFIG) {
        $cloudConfigTypeIndex = 0
        foreach ($definition in $CloudConfigResourceDefinitions) {
            $cloudConfigTypeIndex++
            $typeStarted = Get-Date
            $typeResourceStart = $CloudConfigResources.Count
            $typeWarningCount = 0
            $armTypes = $definition.ResourceTypes -join ', '
            $percentComplete = [int](100 * ($cloudConfigTypeIndex - 1) / $CloudConfigResourceDefinitions.Count)

            Write-Progress -Id 10 -ParentId 1 -Activity "Processing CloudConfig Resource Types" `
                -Status "Subscription $($sub.Name) | $($definition.Name) | $cloudConfigTypeIndex of $($CloudConfigResourceDefinitions.Count)" `
                -PercentComplete $percentComplete
            Write-Host "Starting CloudConfig resource type '$($definition.Name)' in subscription '$($sub.Name)' (ARM type: $armTypes)" -ForegroundColor Cyan

            foreach ($armType in $definition.ResourceTypes) {
                try {
                    $resources = @(Get-AzResource -ResourceType $armType -ErrorAction Stop)
                    foreach ($resource in $resources) {
                        if ($definition.Name -eq 'FunctionApp' -and $resource.Kind -notmatch 'functionapp') {
                            continue
                        }
                        if ($definition.Name -eq 'AppService' -and $resource.Kind -match 'functionapp') {
                            continue
                        }
                        if ($definition.Name -eq 'AzureFrontDoor' -and $resource.Kind -notmatch 'frontdoor') {
                            continue
                        }

                        $CloudConfigResources += [pscustomobject]@{
                            Subscription    = $sub.Name
                            SubscriptionId  = $sub.Id
                            ResourceGroup   = $resource.ResourceGroupName
                            ResourceName    = $resource.Name
                            ResourceId      = $resource.ResourceId
                            ResourceType    = $definition.Name
                            ArmResourceType = if ([string]::IsNullOrWhiteSpace($resource.Type)) { $armType } else { $resource.Type }
                            Kind            = $resource.Kind
                            Region          = if ([string]::IsNullOrWhiteSpace($resource.Location)) { 'global' } else { $resource.Location }
                        }
                    }
                }
                catch {
                    $typeWarningCount++
                    $errorMessage = $_.Exception.Message
                    if ($errorMessage -match '(?i)authorization|authorisation|forbidden|permission|access denied|\b403\b') {
                        Write-Warning "CloudConfig permission warning for '$($definition.Name)' ($armType) in '$($sub.Name)'. Reader access may be missing for this resource type. $errorMessage"
                    }
                    else {
                        Write-Warning "CloudConfig discovery warning for '$($definition.Name)' ($armType) in '$($sub.Name)': $errorMessage"
                    }
                }
            }

            $typeResourceCount = $CloudConfigResources.Count - $typeResourceStart
            $elapsedSeconds = [math]::Round(((Get-Date) - $typeStarted).TotalSeconds, 1)
            Write-Host "Completed CloudConfig resource type '$($definition.Name)' in subscription '$($sub.Name)': $typeResourceCount resource(s), $typeWarningCount warning(s), $elapsedSeconds second(s)" -ForegroundColor Cyan
        }
        Write-Progress -Id 10 -Activity "Processing CloudConfig Resource Types" -Completed
    }

    # VMs  
    if ($Selected.VM) {  
        try {
            Write-Host "Processing Virtual Machines in subscription $($sub.Name)" -ForegroundColor Green
            $vmList = Get-AzVM
            if ($vmList) {
                $vmCount = 0
                foreach ($vm in $vmList) {  
                    $vmCount++
                    $vmPercentComplete = [math]::Round(($vmCount / $vmList.Count) * 100, 1)
                    Write-Progress -Id 2 -ParentId 1 -Activity "Processing Virtual Machines" -Status "Processing VM $vmCount of $($vmList.Count) - $vmPercentComplete% complete" -PercentComplete $vmPercentComplete
                    
                    # Calculate disk information
                $diskCount = 0
                $totalDiskSizeGB = 0         
                # OS Disk - get actual disk object for size
                if ($vm.StorageProfile.OsDisk) {
                    $diskCount++
                    try {
                        if ($vm.StorageProfile.OsDisk.DiskSizeGB) {
                        
                            $totalDiskSizeGB += $vm.StorageProfile.OsDisk.DiskSizeGB
                        } elseif($vm.StorageProfile.OsDisk.ManagedDisk) {
                            # Managed disk - get the disk resource
                            $osDiskName = $vm.StorageProfile.OsDisk.Name
                            $osDisk = Get-AzDisk -ResourceGroupName $vm.ResourceGroupName -DiskName $osDiskName -ErrorAction SilentlyContinue
                            if ($osDisk -and $osDisk.DiskSizeGB) {
                                $totalDiskSizeGB += $osDisk.DiskSizeGB
                            }
                        } else {
                            Write-Warning "Could not get data disk size for disk $($vm.StorageProfile.OsDisk.Name) on VM $($vm.Name)."

                        }
                    } catch {
                        Write-Warning "Could not get OS disk size for VM $($vm.Name): $_"
                    }
                }
                
                # Data Disks - get actual disk objects for sizes
                if ($vm.StorageProfile.DataDisks) {
                    $diskCount += $vm.StorageProfile.DataDisks.Count
                    foreach ($dataDisk in $vm.StorageProfile.DataDisks) {
                        try {
                            if ($dataDisk.DiskSizeGB) {
                              
                                $totalDiskSizeGB += $dataDisk.DiskSizeGB
                            } elseif ($dataDisk.ManagedDisk) {
                                # Managed disk and VM is Powered Off - get the disk resource
                                $diskName = $dataDisk.Name
                                $disk = Get-AzDisk -ResourceGroupName $vm.ResourceGroupName -DiskName $diskName -ErrorAction SilentlyContinue
                                if ($disk -and $disk.DiskSizeGB) {
                                    $totalDiskSizeGB += $disk.DiskSizeGB
                                }
                            } 
                        } catch {
                            Write-Warning "Could not get data disk size for disk $($dataDisk.Name) on VM $($vm.Name): $_"
                        }
                    }
                }
                
                $VMs += [PSCustomObject]@{  
                    Subscription     = $sub.Name  
                    ResourceGroup    = $vm.ResourceGroupName  
                    VMName           = $vm.Name  
                    VMSize           = $vm.HardwareProfile.VmSize  
                    OS               = $vm.StorageProfile.OsDisk.OsType  
                    Region           = $vm.Location
                    DiskCount        = $diskCount
                    VMDiskSizeGiB    = $totalDiskSizeGB
                    VMDiskSizeTiB    = [math]::Round($totalDiskSizeGB / 1024, 4)
                    VMDiskSizeGB     = [math]::Round($totalDiskSizeGB * 1.073741824, 3)
                    VMDiskSizeTB     = [math]::Round($totalDiskSizeGB * 0.001073741824, 4)
                    HasMSSQL         = "No"
                }  
            }
            }
            
            # Get a list of all VMs that have MSSQL in them
            try {
                Write-Host "Identifying SQL Server VMs in subscription $($sub.Name)" -ForegroundColor Green
                $sqlVMs = Get-AzSqlVM -ErrorAction SilentlyContinue
                if ($sqlVMs) {
                    foreach ($sqlVM in $sqlVMs) {
                        # Find the matching VM in our collection and update HasMSSQL flag
                        # Check VM name, subscription, region, AND resource group for accurate matching
                        $matchingVM = $VMs | Where-Object { 
                            $_.VMName -eq $sqlVM.Name -and 
                            $_.Subscription -eq $sub.Name -and
                            $_.Region -eq $sqlVM.Location -and
                            $_.ResourceGroup -eq $sqlVM.ResourceGroupName
                        }
                        if ($matchingVM) {
                            $matchingVM.HasMSSQL = "Yes"
                            Write-Verbose "Updated VM $($sqlVM.Name) in RG $($sqlVM.ResourceGroupName) HasMSSQL flag to Yes"
                        } else {
                            Write-Warning "SQL VM $($sqlVM.Name) in RG $($sqlVM.ResourceGroupName) found but not in VM inventory"
                        }
                    }
                    Write-Host "Found $($sqlVMs.Count) SQL Server VMs in subscription $($sub.Name)" -ForegroundColor Green
                } else {
                    Write-Host "No SQL Server VMs found in subscription $($sub.Name)" -ForegroundColor Yellow
                }
            } catch {
                Write-Warning "Error identifying SQL Server VMs in subscription $($sub.Name): $_"
            }
            
            Write-Progress -Id 2 -Activity "Processing Virtual Machines" -Completed
        } catch {
            Write-Warning "Error getting VMs: $_"
        }  
    }  
    # Storage Accounts - Get all storage accounts once if either STORAGE or FILESHARE is selected
    if ($Selected.STORAGE -or $Selected.FILESHARE) {  
        try {
            $accounts = Get-AzStorageAccount  
            if ($accounts) {
                
                # Process Storage Account metrics if selected
                if ($Selected.STORAGE) {
                    Write-Host "Processing Storage Accounts in subscription $($sub.Name)" -ForegroundColor Green
                    $saCount = 0
                    foreach ($sa in $accounts) {  
                        $saCount++
                        $saPercentComplete = [math]::Round(($saCount / $accounts.Count) * 100, 1)
                        Write-Progress -Id 3 -ParentId 1 -Activity "Processing Storage Account Metrics" -Status "Processing Storage Account $saCount of $($accounts.Count) - $saPercentComplete% complete" -PercentComplete $saPercentComplete
                        try {
                            # Use Get-AzMetric to get detailed storage account metrics
                        $resourceId = $sa.Id
                        $metrics = @("BlobCapacity", "ContainerCount", "BlobCount")
                        $containerCount = 0
                        $blobCount = 0
                        $blobCapacity = 0
                        
                        try {
                            $blobMetrics = Get-AzMetric -ResourceId "$resourceId/blobServices/default" -MetricName $metrics -AggregationType Maximum -StartTime (Get-Date).AddHours(-1) -WarningAction SilentlyContinue
                            $containerCount = ($blobMetrics | Where-Object { $_.id -like "*ContainerCount" }).Data.Maximum | Select-Object -Last 1
                            $blobCount = ($blobMetrics | Where-Object { $_.id -like "*BlobCount" }).Data.Maximum | Select-Object -Last 1
                            $blobCapacity = ($blobMetrics | Where-Object { $_.id -like "*BlobCapacity" }).Data.Maximum | Select-Object -Last 1
                        } catch {
                            Write-Warning "Error getting blob metrics for $($sa.StorageAccountName): $_"
                        }
                        
                        $azSAObj = [ordered] @{}
                        $azSAObj.Add("StorageAccount",$sa.StorageAccountName)
                        $azSAObj.Add("StorageAccountType",$sa.Kind)
                        $azSAObj.Add("HNSEnabled(ADLSGen2)",$sa.EnableHierarchicalNamespace)
                        $azSAObj.Add("StorageAccountSkuName",$sa.Sku.Name)
                        $azSAObj.Add("StorageAccountAccessTier",$sa.AccessTier)
                        $azSAObj.Add("Subscription",$sub.Name)
                        $azSAObj.Add("Region",$sa.PrimaryLocation)
                        $azSAObj.Add("ResourceGroup",$sa.ResourceGroupName)
                        $azSAObj.Add("UsedCapacityBytes",$blobCapacity)
                        $azSAObj.Add("UsedCapacityGiB",[math]::round(($blobCapacity / 1073741824), 0))
                        $azSAObj.Add("UsedCapacityTiB",[math]::round(($blobCapacity / 1073741824 / 1024), 4))
                        $azSAObj.Add("UsedCapacityGB",[math]::round(($blobCapacity / 1000000000), 3))
                        $azSAObj.Add("UsedCapacityTB",[math]::round(($blobCapacity / 1000000000000), 4))
                        $azSAObj.Add("UsedBlobCapacityBytes",$blobCapacity)
                        $azSAObj.Add("UsedBlobCapacityGiB",[math]::round(($blobCapacity / 1073741824), 0))
                        $azSAObj.Add("UsedBlobCapacityTiB",[math]::round(($blobCapacity / 1073741824 / 1024), 4))
                        $azSAObj.Add("UsedBlobCapacityGB",[math]::round(($blobCapacity / 1000000000), 3))
                        $azSAObj.Add("UsedBlobCapacityTB",[math]::round(($blobCapacity / 1000000000000), 4))
                        $azSAObj.Add("BlobContainerCount",$containerCount)
                        $azSAObj.Add("BlobCount",$blobCount)
                        $StorageAccounts += New-Object -TypeName PSObject -Property $azSAObj
                    } catch {
                        Write-Warning "Error getting storage metrics for $($sa.StorageAccountName): $_"
                    }
                    }
                    Write-Progress -Id 3 -Activity "Processing Storage Account Metrics" -Completed
                }
                
                # Process File Shares if selected (separate progress tracking)
                if ($Selected.FILESHARE) {
                    Write-Host "Processing File Shares in subscription $($sub.Name)" -ForegroundColor Green
                    $fileShareCount = 0
                    foreach ($sa in $accounts) {  
                        $fileShareCount++
                        $fsPercentComplete = [math]::Round(($fileShareCount / $accounts.Count) * 100, 1)
                        Write-Progress -Id 4 -ParentId 1 -Activity "Processing File Shares" -Status "Processing Storage Account $fileShareCount of $($accounts.Count) for File Shares - $fsPercentComplete% complete" -PercentComplete $fsPercentComplete
                        try {
                            # Check if this storage account supports Azure Files
                            if (Get-AzureFileSAs -StorageAccount $sa) {
                                $storageAccountFileShares = Get-AzRmStorageShare -StorageAccount $sa
                                $currentFileShareDetails = foreach ($fileShare in $storageAccountFileShares) {
                                    $storageAccountName = $fileShare.StorageAccountName
                                    $resourceGroupName = $fileShare.ResourceGroupName
                                    $shareName = $fileShare.Name
                                    Get-AzRmStorageShare -ResourceGroupName $resourceGroupName -StorageAccountName $storageAccountName -Name $shareName -GetShareUsage
                                }
                                
                                # Process each detailed file share from this storage account
                                foreach ($fileShareInfo in $currentFileShareDetails) {
                                    $fileShareObj = [ordered] @{}
                                    $fileShareObj.Add("Name", $fileShareInfo.Name)
                                    $fileShareObj.Add("StorageAccount", $sa.StorageAccountName)
                                    $fileShareObj.Add("StorageAccountType", $sa.Kind)
                                    $fileShareObj.Add("StorageAccountSkuName", $sa.Sku.Name)
                                    $fileShareObj.Add("StorageAccountAccessTier", $sa.AccessTier)
                                    # Determine file share-specific tier if available. If not present, set to 'Unknown' (do NOT fall back to storage account tier).
                                    $shareTier = $null
                                    if ($fileShareInfo -and $fileShareInfo.PSObject.Properties.Name -contains 'AccessTier') {
                                        $shareTier = $fileShareInfo.AccessTier
                                    } elseif ($fileShareInfo -and $fileShareInfo.Properties -and $fileShareInfo.Properties.AccessTier) {
                                        $shareTier = $fileShareInfo.Properties.AccessTier
                                    }
                                    if (-not $shareTier) { $shareTier = 'Unknown' }
                                    $fileShareObj.Add("ShareTier", $shareTier)
                                    $fileShareObj.Add("Subscription", $sub.Name)
                                    $fileShareObj.Add("Region", $sa.PrimaryLocation)
                                    
                                    if ($fileShareInfo.EnabledProtocols) {
                                        $fileShareObj.Add("ProtocolType", ($fileShareInfo.EnabledProtocols -join ", "))
                                    } elseif ($sa.Kind -eq 'StorageV2') {
                                        # StorageV2 accounts primarily support SMB protocol
                                        $fileShareObj.Add("ProtocolType", "SMB")
                                    } else {
                                        $fileShareObj.Add("ProtocolType", "")
                                    }
                                    $fileShareObj.Add("QuotaGiB", $fileShareInfo.QuotaGiB)
                                    $fileShareObj.Add("QuotaTiB", [math]::round(($fileShareInfo.QuotaGiB / 1024), 3))
                                    $fileShareObj.Add("UsedCapacityBytes", $fileShareInfo.ShareUsageBytes)
                                    $fileShareObj.Add("UsedCapacityGiB", [math]::round(($fileShareInfo.ShareUsageBytes / 1073741824), 0))
                                    $fileShareObj.Add("UsedCapacityTiB", [math]::round(($fileShareInfo.ShareUsageBytes / 1073741824 / 1024), 4))
                                    $fileShareObj.Add("UsedCapacityGB", [math]::round(($fileShareInfo.ShareUsageBytes / 1000000000), 3))
                                    $fileShareObj.Add("UsedCapacityTB", [math]::round(($fileShareInfo.ShareUsageBytes / 1000000000000), 4))

                                    $FileShares += New-Object -TypeName PSObject -Property $fileShareObj
                                }
                            } else {
                                Write-Verbose "Skipping File Share query for $($sa.StorageAccountName) because it does not support Azure Files."
                            }
                        } catch {
                            Write-Warning "Error getting Azure File Storage information from storage account $($sa.StorageAccountName) in subscription $($sub.Name): $_"
                        }
                    }
                    Write-Progress -Id 4 -Activity "Processing File Shares" -Completed
                }
            }
            Write-Progress -Id 3 -Activity "Processing Storage Accounts" -Completed
        } catch {
            Write-Warning "Error getting storage accounts: $_"
        }  
    }
    
    # NetApp Files
    if ($Selected.NETAPP) {
        try {
            Write-Host "Processing NetApp Volumes in subscription $($sub.Name)" -ForegroundColor Green
            # Time window for metric lookup
            $startTime = (Get-Date).AddHours(-1)
            $endTime = Get-Date
            $timeGrain = New-TimeSpan -Hours 1
            # Get all NetApp Files accounts in this subscription
            try {
                # First get all resource groups, then get NetApp accounts from each
                $resourceGroups = Get-AzResourceGroup
                $anfAccounts = @()
                
                foreach ($rg in $resourceGroups) {
                    try {
                        $rgNetAppAccounts = Get-AzNetAppFilesAccount -ResourceGroupName $rg.ResourceGroupName -ErrorAction SilentlyContinue
                        if ($rgNetAppAccounts) {
                            $anfAccounts += $rgNetAppAccounts
                        }
                    } catch {
                        # Continue silently if no NetApp accounts in this resource group
                    }
                }
            } catch {
                Write-Warning "Failed to get NetApp Files accounts in subscription $($sub.Name): $($_.Exception.Message)"
                $anfAccounts = $null
            }
            if ($anfAccounts) {
                $anfCount = 0
                $totalAnfAccounts = ($anfAccounts | Measure-Object).Count
                
                foreach ($account in $anfAccounts) {
                    $anfCount++
                    $anfPercentComplete = [math]::Round(($anfCount / $totalAnfAccounts) * 100, 1)
                    Write-Progress -Id 6 -ParentId 1 -Activity "Processing NetApp Volumes" -Status "Processing NetApp Account $anfCount of $totalAnfAccounts - $anfPercentComplete% complete" -PercentComplete $anfPercentComplete
        
                    try {
                        try {
                            $pools = Get-AzNetAppFilesPool -ResourceGroupName $account.ResourceGroupName -AccountName $account.Name
                        } catch {
                            Write-Warning "Failed to get capacity pools for NetApp account $($account.Name): $($_.Exception.Message)"
                            continue
                        }
                        
                        foreach ($pool in $pools) {
                            try {
                                # Extract just the pool name part (after the last '/' if present)
                                $poolName = if ($pool.Name -like '*/*') {
                                    ($pool.Name -split '/')[-1]
                                } else {
                                    $pool.Name
                                }
                                
                                $volumes = Get-AzNetAppFilesVolume -ResourceGroupName $account.ResourceGroupName -AccountName $account.Name -PoolName $poolName
                            } catch {
                                Write-Warning "Failed to get volumes for capacity pool $($pool.Name) in account $($account.Name): $($_.Exception.Message)"
                                continue
                            }
                            
                            foreach ($vol in $volumes) {
                                # Extract just the volume name part (after the last '/' if present)
                                $volumeName = if ($vol.Name -like '*/*') {
                                    ($vol.Name -split '/')[-1]
                                } else {
                                    $vol.Name
                                }
                                
                                try {
                                    # Get usage metric (LogicalSize)
                                    $usedBytes = 0
                                    try {
                                        # Use ResourceId approach
                                        $metric = Get-AzMetric -ResourceId $vol.Id -StartTime (Get-Date).AddHours(-1) -MetricName "VolumeLogicalSize" -AggregationType Average -WarningAction SilentlyContinue
                                        
                                        if ($metric.Data -and $metric.Data.Count -gt 0) {
                                            $usedBytes = $metric.Data[-1].Average
                                            if (-not $usedBytes) { $usedBytes = 0 }
                                        } else {
                                            Write-Warning "No usage metric data available for NetApp volume $volumeName"
                                        }
                                    } catch {
                                        Write-Warning "Could not get usage metrics for NetApp volume $volumeName - $($_.Exception.Message)"
                                    }
                                    
                                    $netAppObj = [ordered] @{}
                                    $netAppObj.Add("VolumeName", $volumeName)
                                    $netAppObj.Add("VolumeFullPath", $vol.Name)
                                    $netAppObj.Add("ResourceGroup", $account.ResourceGroupName)
                                    $netAppObj.Add("Subscription", $sub.Name)
                                    $netAppObj.Add("Region", $vol.Location)
                                    $netAppObj.Add("NetAppAccount", $account.Name)
                                    $netAppObj.Add("CapacityPool", $pool.Name)
                                    $netAppObj.Add("ProtocolType", ($vol.ProtocolTypes -join ", "))
                                    $netAppObj.Add("FilePath", $vol.CreationToken)
                                    $netAppObj.Add("ProvisionedGiB", [math]::Round($vol.UsageThreshold / 1GB, 2))
                                    $netAppObj.Add("ProvisionedTiB", [math]::Round($vol.UsageThreshold / 1TB, 4))
                                    $netAppObj.Add("ProvisionedGB", [math]::Round($vol.UsageThreshold / 1000000000, 2))
                                    $netAppObj.Add("ProvisionedTB", [math]::Round($vol.UsageThreshold / 1000000000000, 4))
                                    $netAppObj.Add("UsedCapacityBytes", $usedBytes)
                                    $netAppObj.Add("UsedCapacityGiB", [math]::Round($usedBytes / 1GB, 2))
                                    $netAppObj.Add("UsedCapacityTiB", [math]::Round($usedBytes / 1TB, 4))
                                    $netAppObj.Add("UsedCapacityGB", [math]::Round($usedBytes / 1000000000, 2))
                                    $netAppObj.Add("UsedCapacityTB", [math]::Round($usedBytes / 1000000000000, 4))
                                    $netAppObj.Add("ServiceLevel", $pool.ServiceLevel)
                                    $netAppObj.Add("PoolSizeGiB", [math]::Round($pool.Size / 1GB, 2))
                                    $netAppObj.Add("PoolSizeTiB", [math]::Round($pool.Size / 1TB, 4))
                                    
                                    $NetAppVolumes += New-Object -TypeName PSObject -Property $netAppObj
                                } catch {
                                    Write-Warning "Error processing NetApp volume $volumeName - $($_.Exception.Message)"
                                }
                            }
                        }
                    } catch {
                        Write-Warning "Error getting NetApp pools/volumes for account $($account.Name): $($_.Exception.Message)"
                    }
                }
                Write-Progress -Id 6 -Activity "Processing NetApp Volumes" -Completed
            } else {
                Write-Host "No NetApp Files accounts found in subscription $($sub.Name)" -ForegroundColor Yellow
            }
        } catch {
            Write-Warning "Error during NetApp Files processing in subscription $($sub.Name): $($_.Exception.Message)"
        }
    }
    
    # SQL Managed Instances
    if ($Selected.SQL) {
        try {
            Write-Host "Processing SQL Managed Instances in subscription $($sub.Name)" -ForegroundColor Green
            $sqlMIList = Get-AzSqlInstance

            if ($sqlMIList) {
                $sqlMICount = 0
                foreach ($sqlMI in $sqlMIList) {
                    $sqlMICount++
                    $sqlMIPercentComplete = [math]::Round(($sqlMICount / $sqlMIList.Count) * 100, 1)
                    Write-Progress -Id 7 -ParentId 1 -Activity "Processing SQL Managed Instances" -Status "Processing SQL MI $sqlMICount of $($sqlMIList.Count) - $sqlMIPercentComplete% complete" -PercentComplete $sqlMIPercentComplete
                    
                    try {
                        # Get storage metrics for SQL MI
                        $storageUsedGB = 0
                        $storageAllocatedGB = 0
                        $storageUsedMB = 0
                        # Binary TiB values computed from MB (1024-based) for clarity
                        $storageUsedTiBBinary = 0
                        $storageAllocatedTiBBinary = 0
                        
                        try {
                            # Get storage usage metrics from Azure Monitor - using shorter time window for efficiency
                            $storageMetrics = Get-AzMetric -ResourceId $sqlMI.Id -StartTime (Get-Date).AddHours(-1) -MetricNames @("storage_space_used_mb") -AggregationType Maximum -WarningAction SilentlyContinue
                            
                            if ($storageMetrics) {
                                foreach ($metric in $storageMetrics) {
                                    if ($metric.Data -and $metric.Data.Count -gt 0) {
                                        $latestValue = $metric.Data[-1].Maximum
                                        if (-not $latestValue) { $latestValue = 0 }
                                        switch ($metric.Name.Value) {
                                            "storage_space_used_mb" {
                                                $valueMiB = [double]$latestValue
                                                $storageUsedMB = $valueMiB
                                                $valueBytes = $valueMiB * 1048576.0    # 1 MiB = 1,048,576 bytes (IEC)
                                                # Decimal GB (SI): 1 GB = 1,000,000,000 bytes
                                                $storageUsedGB = [math]::Round($valueBytes / 1000000000.0, 2)
                                                # Binary TiB (IEC): 1 TiB = 1024^4 bytes
                                                $storageUsedTiBBinary = [math]::Round($valueBytes / 1099511627776.0, 4)
                                                                    }
                                                                    "reserved_storage_mb" {
                                                $valueMiB = [double]$latestValue
                                                $valueBytes = $valueMiB * 1048576.0
                                                $storageAllocatedGB = [math]::Round($valueBytes / 1000000000.0, 2)
                                                $storageAllocatedTiBBinary = [math]::Round($valueBytes / 1099511627776.0, 4)
                                            }
                                        }
                                    }
                                }
                                Write-Verbose "Retrieved storage metrics for SQL MI $($sqlMI.ManagedInstanceName) - Used: $storageUsedGB GB, Allocated: $storageAllocatedGB GB"
                            }
                        } catch {
                            Write-Warning "Could not get storage metrics for SQL Managed Instance $($sqlMI.ManagedInstanceName): $($_.Exception.Message)"
                        }
                        
                        $sqlMIObj = [ordered] @{}
                        $sqlMIObj.Add("Subscription", $sub.Name)
                        $sqlMIObj.Add("ResourceGroup", $sqlMI.ResourceGroupName)
                        $sqlMIObj.Add("ManagedInstanceName", $sqlMI.ManagedInstanceName)
                        $sqlMIObj.Add("Region", $sqlMI.Location)
                        $sqlMIObj.Add("vCores", $sqlMI.VCores)
                        $sqlMIObj.Add("StorageSizeGB", $sqlMI.StorageSizeInGB)
                        # StorageUsed metrics: MB (source), GiB/TiB (binary), GB/TB (decimal)
                        $sqlMIObj.Add("StorageUsedMB", $storageUsedMB)
                        $sqlMIObj.Add("StorageUsedGiB", [math]::Round($storageUsedMB / 1024, 3))
                        $sqlMIObj.Add("StorageUsedTiB", $storageUsedTiBBinary)
                        $sqlMIObj.Add("StorageUsedGB", $storageUsedGB)
                        $sqlMIObj.Add("StorageUsedTB", [math]::Round($storageUsedGB / 1000, 4))
                        # StorageAllocated metrics: GiB/TiB (binary), GB/TB (decimal)
                        $sqlMIObj.Add("StorageAllocatedGiB", [math]::Round($storageAllocatedGB * 1.073741824, 3))
                        $sqlMIObj.Add("StorageAllocatedTiB", $storageAllocatedTiBBinary)
                        $sqlMIObj.Add("StorageAllocatedGB", $storageAllocatedGB)
                        $sqlMIObj.Add("StorageAllocatedTB", [math]::Round($storageAllocatedGB / 1000, 4))
                        $sqlMIObj.Add("LicenseType", $sqlMI.LicenseType)
                        $sqlMIObj.Add("State", $sqlMI.State)
                        $sqlMIObj.Add("SubnetId", $sqlMI.SubnetId)
                        
                        $SqlInstancesInventory += New-Object -TypeName PSObject -Property $sqlMIObj
                        Write-Verbose "Successfully processed SQL Managed Instance: $($sqlMI.ManagedInstanceName)"
                        
                        # Get databases for this SQL Managed Instance (not added to summary)
                        try {
                            Write-Verbose "Collecting databases for SQL MI: $($sqlMI.ManagedInstanceName)"
                            $miDatabases = Get-AzSqlInstanceDatabase -InstanceName $sqlMI.ManagedInstanceName -ResourceGroupName $sqlMI.ResourceGroupName -ErrorAction SilentlyContinue
                            
                            if ($miDatabases) {
                                foreach ($miDb in $miDatabases) {
                                    # Skip system databases
                                    if ($miDb.Name -in @('master', 'msdb', 'tempdb', 'model')) { continue }
                                    
                                    # Get retention policies for this database
                                    $ltrPolicyJson = $null
                                    $strPolicyJson = $null
                                    
                                    try {
                                        # Get Long-Term Retention policy
                                        $ltrPolicy = Get-AzSqlInstanceDatabaseBackupLongTermRetentionPolicy -InstanceName $sqlMI.ManagedInstanceName -DatabaseName $miDb.Name -ResourceGroupName $sqlMI.ResourceGroupName -ErrorAction SilentlyContinue
                                        if ($ltrPolicy) {
                                            $ltrPolicyJson = $ltrPolicy | ConvertTo-Json -Compress
                                        }
                                    } catch {
                                        Write-Warning "Could not get LTR policy for database $($miDb.Name): $($_.Exception.Message)"
                                    }
                                    
                                    try {
                                        # Get Short-Term Retention policy
                                        $strPolicy = Get-AzSqlInstanceDatabaseBackupShortTermRetentionPolicy -InstanceName $sqlMI.ManagedInstanceName -DatabaseName $miDb.Name -ResourceGroupName $sqlMI.ResourceGroupName -ErrorAction SilentlyContinue
                                        if ($strPolicy) {
                                            $strPolicyJson = $strPolicy | ConvertTo-Json -Compress
                                        }
                                    } catch {
                                        Write-Warning "Could not get STR policy for database $($miDb.Name): $($_.Exception.Message)"
                                    }
                                    
                                    $miDbObj = [ordered]@{
                                        "Subscription" = $sub.Name
                                        "ResourceGroup" = $sqlMI.ResourceGroupName
                                        "ManagedInstanceName" = $sqlMI.ManagedInstanceName
                                        "DatabaseName" = $miDb.Name
                                        "Status" = $miDb.Status
                                        "CreationDate" = $miDb.CreationDate
                                        "Collation" = $miDb.Collation
                                        "Region" = $sqlMI.Location
                                        "LongTermRetentionPolicyJson" = $ltrPolicyJson
                                        "ShortTermRetentionPolicyJson" = $strPolicyJson
                                    }
                                    
                                    $SqlMIDbInventory += New-Object -TypeName PSObject -Property $miDbObj
                                }
                                Write-Verbose "Collected $($miDatabases.Count) databases for SQL MI: $($sqlMI.ManagedInstanceName)"
                            }
                        } catch {
                            Write-Warning "Could not get databases for SQL Managed Instance $($sqlMI.ManagedInstanceName): $($_.Exception.Message)"
                        }
                    } catch {
                        Write-Warning "Error processing SQL Managed Instance $($sqlMI.ManagedInstanceName): $($_.Exception.Message)"
                    }
                }
                Write-Progress -Id 7 -Activity "Processing SQL Managed Instances" -Completed
            } else {
                Write-Host "No SQL Managed Instances found in subscription $($sub.Name)" -ForegroundColor Yellow
            }
        } catch {
            Write-Warning "Error during SQL Managed Instances processing in subscription $($sub.Name): $($_.Exception.Message)"
        }
    }

    # SQL Logical Servers & Databases
    if ($Selected.SQL) {
        try {
            Write-Host "Processing Azure SQL Servers and Databases in subscription $($sub.Name)" -ForegroundColor Green
            try {
                $sqlServers = Get-AzSqlServer -ErrorAction Stop
            } catch {
                Write-Warning "Unable to list SQL servers in subscription $($sub.Name): $($_.Exception.Message)"
                $sqlServers = $null
            }

            if ($sqlServers) {
                $sqlServerIdx = 0
                foreach ($sqlServer in $sqlServers) {
                    $sqlServerIdx++
                    Write-Progress -Id 8 -ParentId 1 -Activity "Processing SQL Servers" -Status "Server $sqlServerIdx of $($sqlServers.Count) - $($sqlServer.ServerName)" -PercentComplete ([math]::Round(($sqlServerIdx / $sqlServers.Count) * 100,1))
                    try {
                        $sqlDBs = Get-AzSqlDatabase -ServerName $sqlServer.ServerName -ResourceGroupName $sqlServer.ResourceGroupName -ErrorAction Stop | Where-Object {
                            $_.Edition -ne "DataWarehouse" -and   # Exclude DW
                            $_.SkuName -notmatch "^DW" -and       # Exclude DW Gen1/Gen2
                            $_.SkuName -notmatch "Synapse"        # Exclude Synapse SKUs
                        }
                    } catch {
                        Write-Warning "Could not enumerate databases for SQL server $($sqlServer.ServerName): $($_.Exception.Message)"
                        continue
                    }

                    foreach ($sqlDB in $sqlDBs) {
                        # Skip system DBs and Data Warehouse databases (already filtered above)
                        if ($sqlDB.SkuName -eq 'System') { continue }

                        $sqlObj = [ordered]@{}
                        $sqlObj.Add("Subscription", $sub.Name)
                        $sqlObj.Add("ResourceGroup", $sqlServer.ResourceGroupName)
                        $sqlObj.Add("Server", $sqlServer.ServerName)
                        $sqlObj.Add("Database", $sqlDB.DatabaseName)
                        $sqlObj.Add("Edition", $sqlDB.Edition)
                        $sqlObj.Add("InstanceType", $sqlDB.SkuName)
                        $sqlObj.Add("MaxSizeGiB", [math]::Round(($sqlDB.MaxSizeBytes / 1073741824), 0))
                        $sqlObj.Add("MaxSizeTiB", [math]::Round(($sqlDB.MaxSizeBytes / 1099511627776), 4))
                        $sqlObj.Add("MaxSizeGB", [math]::Round(($sqlDB.MaxSizeBytes / 1000000000), 3))
                        $sqlObj.Add("MaxSizeTB", [math]::Round(($sqlDB.MaxSizeBytes / 1000000000000), 4))
                        $sqlObj.Add("Region", $sqlDB.Location)
                        $sqlObj.Add("DatabaseId", $sqlDB.DatabaseId)
                        $sqlObj.Add("Status", $sqlDB.Status)

                        # Get allocated and used storage metrics (Maximum over last 24h)
                        $allocatedVal = $null
                        $usedVal = $null
                        try {
                            # Single call for both metrics reduces API calls and keeps timing/aggregation identical
                            $metrics = Get-AzMetric -ResourceId $sqlDB.ResourceId -MetricNames @("allocated_data_storage","storage") -AggregationType Maximum -StartTime (Get-Date).AddHours(-1) -WarningAction SilentlyContinue

                            # Map returned metrics back to the named variables for compatibility with existing logic
                            $allocatedMetric = $null
                            $usedMetric = $null
                            if ($metrics) {
                                $allocatedMetric = $metrics | Where-Object { $_.Name.Value -eq "allocated_data_storage" } | Select-Object -First 1
                                $usedMetric = $metrics | Where-Object { $_.Name.Value -eq "storage" } | Select-Object -First 1
                            }

                            if ($allocatedMetric -and $allocatedMetric.Data -and $allocatedMetric.Data.Count -gt 0) {
                                # pick the last non-null Maximum datapoint
                                $allocatedVal = ($allocatedMetric.Data | ForEach-Object { $_.Maximum } | Where-Object { $_ -ne $null } | Select-Object -Last 1)
                            }
                            if ($usedMetric -and $usedMetric.Data -and $usedMetric.Data.Count -gt 0) {
                                $usedVal = ($usedMetric.Data | ForEach-Object { $_.Maximum } | Where-Object { $_ -ne $null } | Select-Object -Last 1)
                            }
                        } catch {
                            # leave as $null if metrics fail
                            $allocatedVal = $null
                            $usedVal = $null
                        }

                        # Normalize numeric values to doubles for calculations
                        $allocatedBytes = if ($allocatedVal -ne $null) { [double]$allocatedVal } else { $null }
                        $usedBytes = if ($usedVal -ne $null) { [double]$usedVal } else { $null }

                        $sqlObj.Add("Allocated_Bytes", $allocatedBytes)
                        $sqlObj.Add("Utilized_Bytes", $usedBytes)
                        if ($allocatedBytes) { 
                            $sqlObj.Add("Allocated_GiB", [math]::Round($allocatedBytes / 1073741824, 3))
                            $sqlObj.Add("Allocated_TiB", [math]::Round($allocatedBytes / 1099511627776, 4))
                            $sqlObj.Add("Allocated_GB", [math]::Round($allocatedBytes / 1000000000, 3))
                            $sqlObj.Add("Allocated_TB", [math]::Round($allocatedBytes / 1000000000000, 4))
                        } else { 
                            $sqlObj.Add("Allocated_GiB", $null)
                            $sqlObj.Add("Allocated_TiB", $null) 
                            $sqlObj.Add("Allocated_GB", $null)
                            $sqlObj.Add("Allocated_TB", $null)
                        }
                        if ($usedBytes) { 
                            $sqlObj.Add("Utilized_GiB", [math]::Round($usedBytes / 1073741824, 3))
                            $sqlObj.Add("Utilized_TiB", [math]::Round($usedBytes / 1099511627776, 4))
                            $sqlObj.Add("Utilized_GB", [math]::Round($usedBytes / 1000000000, 3))
                            $sqlObj.Add("Utilized_TB", [math]::Round($usedBytes / 1000000000000, 4))
                        } else { 
                            $sqlObj.Add("Utilized_GiB", $null)
                            $sqlObj.Add("Utilized_TiB", $null)
                            $sqlObj.Add("Utilized_GB", $null) 
                            $sqlObj.Add("Utilized_TB", $null)
                        }

                        # Compute percent used. Prefer allocated metric; if missing, fall back to MaxSizeBytes from the DB resource
                        $percentUsed = $null
                        if ($usedBytes -ne $null -and $allocatedBytes -ne $null -and $allocatedBytes -gt 0) {
                            $percentUsed = [math]::Round((($usedBytes / $allocatedBytes) * 100), 2)
                        } elseif ($usedBytes -ne $null -and $sqlDB.MaxSizeBytes -ne $null -and $sqlDB.MaxSizeBytes -gt 0) {
                            $percentUsed = [math]::Round((($usedBytes / [double]$sqlDB.MaxSizeBytes) * 100), 2)
                        }
                        $sqlObj.Add("PercentUsed", $percentUsed)

                        # STR / LTR policies (best-effort; master & some instance types may not support)
                        try {
                            $ltr = Get-AzSqlDatabaseBackupLongTermRetentionPolicy -ServerName $sqlDB.ServerName -DatabaseName $sqlDB.DatabaseName -ResourceGroupName $sqlDB.ResourceGroupName -ErrorAction SilentlyContinue
                        } catch { $ltr = $null }
                        try {
                            $str = Get-AzSqlDatabaseBackupShortTermRetentionPolicy -ServerName $sqlDB.ServerName -DatabaseName $sqlDB.DatabaseName -ResourceGroupName $sqlDB.ResourceGroupName -ErrorAction SilentlyContinue
                        } catch { $str = $null }
                        $sqlObj.Add("LTRWeeklyRetention", ($ltr.WeeklyRetention -as [string]))
                        $sqlObj.Add("LTRMonthlyRetention", ($ltr.MonthlyRetention -as [string]))
                        $sqlObj.Add("PITR_Days", ($str.RetentionDays -as [string]))

                        $SqlDbInventory += New-Object -TypeName PSObject -Property $sqlObj
                    }
                }
                Write-Progress -Id 8 -Activity "Processing SQL Servers" -Completed
            }
        } catch {
            Write-Warning "Error processing SQL servers/databases in subscription $($sub.Name): $($_.Exception.Message)"
        }

        # MySQL Servers (part of SQL inventory)
        try {
            Write-Host "Processing MySQL servers in subscription $($sub.Name)" -ForegroundColor Green
            
            $allMySQLServers = @()
            
            try {
                # Get all MySQL flexible servers at subscription level
                Write-Progress -Id 10 -ParentId 1 -Activity "Discovering MySQL Servers" -Status "Getting MySQL Flexible Servers..." -PercentComplete 25
                $mysqlFlexibleServers = Get-AzMySqlFlexibleServer -ErrorAction SilentlyContinue
                if ($mysqlFlexibleServers) {
                    $allMySQLServers += $mysqlFlexibleServers | ForEach-Object {
                        $_ | Add-Member -NotePropertyName "ServerType" -NotePropertyValue "Flexible" -PassThru |
                             Add-Member -NotePropertyName "ResourceGroupName" -NotePropertyValue ($_.Id -split '/')[4] -PassThru
                    }
                }
                
                # Get all MySQL single servers at subscription level (deprecated but may still exist)
                Write-Progress -Id 10 -ParentId 1 -Activity "Discovering MySQL Servers" -Status "Getting MySQL Single Servers..." -PercentComplete 50
                $mysqlSingleServers = Get-AzMySqlServer -ErrorAction SilentlyContinue
                if ($mysqlSingleServers) {
                    $allMySQLServers += $mysqlSingleServers | ForEach-Object {
                        $_ | Add-Member -NotePropertyName "ServerType" -NotePropertyValue "Single" -PassThru |
                             Add-Member -NotePropertyName "ResourceGroupName" -NotePropertyValue ($_.Id -split '/')[4] -PassThru
                    }
                }
            } catch {
                Write-Warning "Unable to collect MySQL information from subscription: $($sub.Name). Error: $($_.Exception.Message)"
            }
            
            Write-Progress -Id 10 -Activity "Discovering MySQL Servers" -Status "Discovery Complete" -PercentComplete 100
            Start-Sleep -Milliseconds 100  # Brief pause to ensure progress bar displays properly
            Write-Progress -Id 10 -Activity "Discovering MySQL Servers" -Completed
            
            if ($allMySQLServers -and $allMySQLServers.Count -gt 0) {
                $mysqlCount = 0
                foreach ($mysqlServer in $allMySQLServers) {
                        $mysqlCount++
                        $mysqlPercentComplete = [math]::Round(($mysqlCount / $allMySQLServers.Count) * 100, 1)
                        Write-Progress -Id 11 -ParentId 1 -Activity "Processing MySQL Servers" -Status "Processing MySQL $mysqlCount of $($allMySQLServers.Count) - $mysqlPercentComplete% complete" -PercentComplete $mysqlPercentComplete
                        
                        try {
                            # Build MySQL object
                            $mysqlObj = [ordered]@{
                                "Id" = $mysqlServer.Id
                                "Subscription" = $sub.Name
                                "ResourceGroupName" = $mysqlServer.ResourceGroupName
                                "Name" = $mysqlServer.Name
                                "ServerType" = $mysqlServer.ServerType
                                "Location" = $mysqlServer.Location
                                "Region" = $mysqlServer.Location
                                "Version" = $mysqlServer.Version
                                "FullyQualifiedDomainName" = $mysqlServer.FullyQualifiedDomainName
                                "BackupRetentionDays" = $mysqlServer.BackupRetentionDays
                                "StorageSku" = $mysqlServer.StorageSku
                                "SkuName" = $mysqlServer.SkuName
                            }
                            
                            # Get storage size based on server type (different properties for different types)
                            if ($mysqlServer.ServerType -eq "Flexible") {
                                # Flexible servers typically have StorageInMb or StorageGB properties
                                if ($mysqlServer.StorageSizeGB) {
                                    $storageGB = $mysqlServer.StorageSizeGB
                                    $storageMB = [math]::Round($storageGB * 1024, 2)
                                    $mysqlObj.Add("StorageMB", $storageMB)
                                    $mysqlObj.Add("StorageGiB", [math]::Round($storageMB / 1024, 2))
                                    $mysqlObj.Add("StorageTiB", [math]::Round($storageMB / 1048576, 4))
                                    $mysqlObj.Add("StorageGB", $storageGB)
                                    $mysqlObj.Add("StorageTB", [math]::Round($storageGB / 1000, 4))
                                } elseif ($mysqlServer.StorageInMb) {
                                    $storageMB = $mysqlServer.StorageInMb
                                    $storageGB = [math]::Round($storageMB / 1024, 2)
                                    $mysqlObj.Add("StorageMB", $storageMB)
                                    $mysqlObj.Add("StorageGiB", [math]::Round($storageMB / 1024, 2))
                                    $mysqlObj.Add("StorageTiB", [math]::Round($storageMB / 1048576, 4))
                                    $mysqlObj.Add("StorageGB", [math]::Round($storageMB * 1.048576, 2))
                                    $mysqlObj.Add("StorageTB", [math]::Round($storageMB * 0.001048576, 4))
                                } else {
                                    $mysqlObj.Add("StorageMB", $null)
                                    $mysqlObj.Add("StorageGiB", $null)
                                    $mysqlObj.Add("StorageTiB", $null)
                                    $mysqlObj.Add("StorageGB", $null)
                                    $mysqlObj.Add("StorageTB", $null)
                                }
                            } elseif ($mysqlServer.ServerType -eq "Single") {
                                # Single servers have StorageProfile.StorageMb structure
                                if ($mysqlServer.StorageProfile -and $mysqlServer.StorageProfile.StorageMb) {
                                    $storageMB = $mysqlServer.StorageProfile.StorageMb
                                    $storageGB = [math]::Round($storageMB / 1024, 2)
                                    $mysqlObj.Add("StorageMB", $storageMB)
                                    $mysqlObj.Add("StorageGiB", [math]::Round($storageMB / 1024, 2))
                                    $mysqlObj.Add("StorageTiB", [math]::Round($storageMB / 1048576, 4))
                                    $mysqlObj.Add("StorageGB", [math]::Round($storageMB * 1.048576, 2))
                                    $mysqlObj.Add("StorageTB", [math]::Round($storageMB * 0.001048576, 4))
                                } elseif ($mysqlServer.StorageSizeGB) {
                                    # Fallback to direct StorageGB if StorageProfile is not available
                                    $storageGB = $mysqlServer.StorageSizeGB
                                    $storageMB = [math]::Round($storageGB * 1024, 2)
                                    $mysqlObj.Add("StorageMB", $storageMB)
                                    $mysqlObj.Add("StorageGiB", [math]::Round($storageMB / 1024, 2))
                                    $mysqlObj.Add("StorageTiB", [math]::Round($storageMB / 1048576, 4))
                                    $mysqlObj.Add("StorageGB", $storageGB)
                                    $mysqlObj.Add("StorageTB", [math]::Round($storageGB / 1000, 4))
                                } else {
                                    $mysqlObj.Add("StorageMB", $null)
                                    $mysqlObj.Add("StorageGiB", $null)
                                    $mysqlObj.Add("StorageTiB", $null)
                                    $mysqlObj.Add("StorageGB", $null)
                                    $mysqlObj.Add("StorageTB", $null)
                                }
                            } else {
                                # Unknown server type - try common properties
                                if ($mysqlServer.StorageGB) {
                                    $storageGB = $mysqlServer.StorageGB
                                    $storageMB = [math]::Round($storageGB * 1024, 2)
                                    $mysqlObj.Add("StorageMB", $storageMB)
                                    $mysqlObj.Add("StorageGiB", [math]::Round($storageMB / 1024, 2))
                                    $mysqlObj.Add("StorageTiB", [math]::Round($storageMB / 1048576, 4))
                                    $mysqlObj.Add("StorageGB", $storageGB)
                                    $mysqlObj.Add("StorageTB", [math]::Round($storageGB / 1000, 4))
                                } else {
                                    $mysqlObj.Add("StorageMB", $null)
                                    $mysqlObj.Add("StorageGiB", $null)
                                    $mysqlObj.Add("StorageTiB", $null)
                                    $mysqlObj.Add("StorageGB", $null)
                                    $mysqlObj.Add("StorageTB", $null)
                                }
                            }
                            
                            # Get metrics for storage usage
                            $id = $mysqlServer.Id
                            
                            # Storage Used
                            try {
                                $storageUsedMetric = (Get-AzMetric -WarningAction SilentlyContinue -ResourceId $id -MetricName storage_used -AggregationType Maximum -StartTime (Get-Date).AddHours(-1)).Data.Maximum | Select-Object -Last 1
                                if ($storageUsedMetric) {
                                    $storageUsedMB = [math]::Round($storageUsedMetric / (1024 * 1024), 2)  # Convert bytes to MiB
                                    $storageUsedGiB = [math]::Round($storageUsedMetric / 1073741824, 4)  # Convert bytes to GiB
                                    $storageUsedTiB = [math]::Round($storageUsedMetric / 1099511627776, 4)  # Convert bytes to TiB
                                    $storageUsedGB = [math]::Round($storageUsedMetric / 1000000000, 4)  # Convert bytes to GB
                                    $storageUsedTB = [math]::Round($storageUsedMetric / 1000000000000, 4)  # Convert bytes to TB
                                } else {
                                    $storageUsedMB = $null
                                    $storageUsedGiB = $null
                                    $storageUsedTiB = $null
                                    $storageUsedGB = $null
                                    $storageUsedTB = $null
                                }
                                $mysqlObj.Add("StorageUsedBytes", $storageUsedMetric)
                                $mysqlObj.Add("StorageUsedMB", $storageUsedMB)
                                $mysqlObj.Add("StorageUsedGiB", $storageUsedGiB)
                                $mysqlObj.Add("StorageUsedTiB", $storageUsedTiB)
                                $mysqlObj.Add("StorageUsedGB", $storageUsedGB)
                                $mysqlObj.Add("StorageUsedTB", $storageUsedTB)
                            } catch {
                                $mysqlObj.Add("StorageUsedBytes", $null)
                                $mysqlObj.Add("StorageUsedMB", $null)
                                $mysqlObj.Add("StorageUsedGiB", $null)
                                $mysqlObj.Add("StorageUsedTiB", $null)
                                $mysqlObj.Add("StorageUsedGB", $null)
                                $mysqlObj.Add("StorageUsedTB", $null)
                            }
                            
                            # Storage Percent
                            try {
                                $storagePercentMetric = (Get-AzMetric -WarningAction SilentlyContinue -ResourceId $id -MetricName storage_percent -AggregationType Maximum -StartTime (Get-Date).AddHours(-1)).Data.Maximum | Select-Object -Last 1
                                $mysqlObj.Add("StoragePercent", $storagePercentMetric)
                            } catch {
                                $mysqlObj.Add("StoragePercent", $null)
                            }

                            
                            $MySQLServers += New-Object -TypeName PSObject -Property $mysqlObj
                            Write-Verbose "Added MySQL server $($mysqlServer.Name)"
                        } catch {
                            Write-Warning "Error processing MySQL server $($mysqlServer.Name): $($_.Exception.Message)"
                            
                            # Create minimal object on error
                            $mysqlObj = [ordered]@{
                                "Id" = $mysqlServer.Id
                                "Name" = $mysqlServer.Name
                                "ServerType" = $mysqlServer.ServerType
                                "Error" = $_.Exception.Message
                            }
                            $MySQLServers += New-Object -TypeName PSObject -Property $mysqlObj
                    }
                }
                Write-Progress -Id 11 -ParentId 1 -Activity "Processing MySQL Servers" -Completed
            } else {
                Write-Host "No MySQL servers found in subscription $($sub.Name)" -ForegroundColor Yellow
            }
            
        } catch {
            Write-Warning "Error processing MySQL servers in subscription $($sub.Name): $($_.Exception.Message)"
        }

        # PostgreSQL Servers (part of SQL inventory)
        try {
            Write-Host "Processing PostgreSQL servers in subscription $($sub.Name)" -ForegroundColor Green
            
            $allPostgreSQLServers = @()
            
            try {
                # Get all PostgreSQL flexible servers at subscription level
                Write-Progress -Id 12 -ParentId 1 -Activity "Discovering PostgreSQL Servers" -Status "Getting PostgreSQL Flexible Servers..." -PercentComplete 25
                $postgresFlexibleServers = Get-AzPostgreSqlFlexibleServer -ErrorAction SilentlyContinue
                if ($postgresFlexibleServers) {
                    $allPostgreSQLServers += $postgresFlexibleServers | ForEach-Object {
                        $_ | Add-Member -NotePropertyName "ServerType" -NotePropertyValue "Flexible" -PassThru |
                             Add-Member -NotePropertyName "ResourceGroupName" -NotePropertyValue ($_.Id -split '/')[4] -PassThru
                    }
                }
                
                # Get all PostgreSQL single servers at subscription level (deprecated but may still exist)
                Write-Progress -Id 12 -ParentId 1 -Activity "Discovering PostgreSQL Servers" -Status "Getting PostgreSQL Single Servers..." -PercentComplete 50
                $postgresSingleServers = Get-AzPostgreSqlServer -ErrorAction SilentlyContinue
                if ($postgresSingleServers) {
                    $allPostgreSQLServers += $postgresSingleServers | ForEach-Object {
                        $_ | Add-Member -NotePropertyName "ServerType" -NotePropertyValue "Single" -PassThru |
                             Add-Member -NotePropertyName "ResourceGroupName" -NotePropertyValue ($_.Id -split '/')[4] -PassThru
                    }
                }
            } catch {
                Write-Warning "Unable to collect PostgreSQL information from subscription: $($sub.Name). Error: $($_.Exception.Message)"
            }
            
            Write-Progress -Id 12 -Activity "Discovering PostgreSQL Servers" -Status "Discovery Complete" -PercentComplete 100
            Start-Sleep -Milliseconds 100  # Brief pause to ensure progress bar displays properly
            Write-Progress -Id 12 -Activity "Discovering PostgreSQL Servers" -Completed
            
            if ($allPostgreSQLServers -and $allPostgreSQLServers.Count -gt 0) {
                $postgresCount = 0
                foreach ($postgresServer in $allPostgreSQLServers) {
                        $postgresCount++
                        $postgresPercentComplete = [math]::Round(($postgresCount / $allPostgreSQLServers.Count) * 100, 1)
                        Write-Progress -Id 13 -ParentId 1 -Activity "Processing PostgreSQL Servers" -Status "Processing PostgreSQL $postgresCount of $($allPostgreSQLServers.Count) - $postgresPercentComplete% complete" -PercentComplete $postgresPercentComplete
                        
                        try {
                            # Build PostgreSQL object
                            $postgresObj = [ordered]@{
                                "Subscription" = $sub.Name
                                "ResourceGroupName" = $postgresServer.ResourceGroupName
                                "Name" = $postgresServer.Name
                                "Id" = $postgresServer.Id
                                "ServerType" = $postgresServer.ServerType
                                "Location" = $postgresServer.Location
                                "Region" = $postgresServer.Location
                                "Version" = $postgresServer.Version
                                "FullyQualifiedDomainName" = $postgresServer.FullyQualifiedDomainName
                                "BackupRetentionDays" = if ($postgresServer.BackupRetentionDays) { $postgresServer.BackupRetentionDays } elseif ($postgresServer.BackupRetentionDay) { $postgresServer.BackupRetentionDay } elseif ($postgresServer.StorageProfileBackupRetentionDay) { $postgresServer.StorageProfileBackupRetentionDay } else { $null }
                                "SkuName" = $postgresServer.SkuName
                            }
                            
                            # Get storage size based on server type (different properties for different types)
                            if ($postgresServer.ServerType -eq "Flexible") {
                                # Flexible servers have different storage properties
                                if ($postgresServer.StorageSizeGB) {
                                    $storageGB = $postgresServer.StorageSizeGB
                                    $storageMB = $storageGB * 1024
                                    $postgresObj.Add("StorageMB", $storageMB)
                                    $postgresObj.Add("StorageGiB", [math]::Round($storageMB / 1024, 2))
                                    $postgresObj.Add("StorageTiB", [math]::Round($storageMB / 1048576, 4))
                                    $postgresObj.Add("StorageGB", $storageGB)
                                    $postgresObj.Add("StorageTB", [math]::Round($storageGB / 1000, 4))
                                } elseif ($postgresServer.StorageInMb) {
                                    $storageMB = $postgresServer.StorageInMb
                                    $storageGB = [math]::Round($storageMB / 1024, 2)
                                    $postgresObj.Add("StorageMB", $storageMB)
                                    $postgresObj.Add("StorageGiB", [math]::Round($storageMB / 1024, 2))
                                    $postgresObj.Add("StorageTiB", [math]::Round($storageMB / 1048576, 4))
                                    $postgresObj.Add("StorageGB", [math]::Round($storageMB * 1.048576, 2))
                                    $postgresObj.Add("StorageTB", [math]::Round($storageMB * 0.001048576, 4))
                                } else {
                                    $postgresObj.Add("StorageMB", $null)
                                    $postgresObj.Add("StorageGiB", $null)
                                    $postgresObj.Add("StorageTiB", $null)
                                    $postgresObj.Add("StorageGB", $null)
                                    $postgresObj.Add("StorageTB", $null)
                                }
                            } elseif ($postgresServer.ServerType -eq "Single") {
                                # Single servers typically have StorageInMb property
                                if ($postgresServer.StorageInMb) {
                                    $storageMB = $postgresServer.StorageInMb
                                    $storageGB = [math]::Round($storageMB / 1024, 2)
                                    $postgresObj.Add("StorageMB", $storageMB)
                                    $postgresObj.Add("StorageGiB", [math]::Round($storageMB / 1024, 2))
                                    $postgresObj.Add("StorageTiB", [math]::Round($storageMB / 1048576, 4))
                                    $postgresObj.Add("StorageGB", [math]::Round($storageMB * 1.048576, 2))
                                    $postgresObj.Add("StorageTB", [math]::Round($storageMB * 0.001048576, 4))
                                } else {
                                    $postgresObj.Add("StorageMB", $null)
                                    $postgresObj.Add("StorageGiB", $null)
                                    $postgresObj.Add("StorageTiB", $null)
                                    $postgresObj.Add("StorageGB", $null)
                                    $postgresObj.Add("StorageTB", $null)
                                }
                            } else {
                                $postgresObj.Add("StorageMB", $null)
                                $postgresObj.Add("StorageGiB", $null)
                                $postgresObj.Add("StorageTiB", $null)
                                $postgresObj.Add("StorageGB", $null)
                                $postgresObj.Add("StorageTB", $null)
                            }
                            
                            # Get metrics for storage usage
                            $id = $postgresServer.Id
                            
                            # Storage Used
                            try {
                                $storageUsedMetric = (Get-AzMetric -WarningAction SilentlyContinue -ResourceId $id -MetricName storage_used -AggregationType Maximum -StartTime (Get-Date).AddHours(-1)).Data.Maximum | Select-Object -Last 1
                                if ($storageUsedMetric -ne $null) {
                                    $storageUsedBytes = $storageUsedMetric
                                    $storageUsedMiB = [math]::Round($storageUsedBytes / 1048576, 4)
                                    $storageUsedGiB = [math]::Round($storageUsedBytes / 1073741824, 4)
                                    $storageUsedTiB = [math]::Round($storageUsedBytes / 1099511627776, 4)
                                    $storageUsedGB = [math]::Round($storageUsedBytes / 1000000000, 4)
                                    $storageUsedTB = [math]::Round($storageUsedBytes / 1000000000000, 4)
                                } else {
                                    $storageUsedBytes = $null
                                    $storageUsedMiB = $null
                                    $storageUsedGiB = $null
                                    $storageUsedTiB = $null
                                    $storageUsedGB = $null
                                    $storageUsedTB = $null
                                }
                                $postgresObj.Add("StorageUsedBytes", $storageUsedBytes)
                                $postgresObj.Add("StorageUsedMiB", $storageUsedMiB)
                                $postgresObj.Add("StorageUsedGiB", $storageUsedGiB)
                                $postgresObj.Add("StorageUsedTiB", $storageUsedTiB)
                                $postgresObj.Add("StorageUsedGB", $storageUsedGB)
                                $postgresObj.Add("StorageUsedTB", $storageUsedTB)
                            } catch {
                                $postgresObj.Add("StorageUsedBytes", $null)
                                $postgresObj.Add("StorageUsedMiB", $null)
                                $postgresObj.Add("StorageUsedGiB", $null)
                                $postgresObj.Add("StorageUsedTiB", $null)
                                $postgresObj.Add("StorageUsedGB", $null)
                                $postgresObj.Add("StorageUsedTB", $null)
                            }
                            
                            # Storage Percent
                            try {
                                $storagePercentMetric = (Get-AzMetric -WarningAction SilentlyContinue -ResourceId $id -MetricName storage_percent -AggregationType Maximum -StartTime (Get-Date).AddHours(-1)).Data.Maximum | Select-Object -Last 1
                                $postgresObj.Add("StoragePercent", $storagePercentMetric)
                            } catch {
                                $postgresObj.Add("StoragePercent", $null)
                            }
                            
                            $PostgreSQLServers += New-Object -TypeName PSObject -Property $postgresObj
                            Write-Verbose "Added PostgreSQL server $($postgresServer.Name)"
                        } catch {
                            Write-Warning "Error processing PostgreSQL server $($postgresServer.Name): $($_.Exception.Message)"
                            
                            # Create minimal object on error
                            $postgresObj = [ordered]@{
                                "Id" = $postgresServer.Id
                                "Name" = $postgresServer.Name
                                "ServerType" = $postgresServer.ServerType
                                "Error" = $_.Exception.Message
                            }
                            $PostgreSQLServers += New-Object -TypeName PSObject -Property $postgresObj
                    }
                }
                Write-Progress -Id 13 -ParentId 1 -Activity "Processing PostgreSQL Servers" -Completed
            } else {
                Write-Host "No PostgreSQL servers found in subscription $($sub.Name)" -ForegroundColor Yellow
            }
        } catch {
            Write-Warning "Error processing PostgreSQL servers in subscription $($sub.Name): $($_.Exception.Message)"
        }
    }
    
    # CosmosDB Accounts
    if ($Selected.COSMOS) {
        try {
            Write-Host "Processing CosmosDB accounts in subscription $($sub.Name)" -ForegroundColor Green
            
            # Get all resource groups in the subscription
            $resourceGroups = Get-AzResourceGroup -ErrorAction SilentlyContinue
            if (-not $resourceGroups) {
                Write-Host "No resource groups found in subscription $($sub.Name)" -ForegroundColor Yellow
                continue
            }
            
            $allCosmosAccounts = @()
            $rgCount = 0
            
            # Iterate through each resource group to find CosmosDB accounts
            foreach ($rg in $resourceGroups) {
                $rgCount++
                Write-Progress -Id 8 -ParentId 1 -Activity "Scanning Resource Groups for CosmosDB" -Status "Resource Group $rgCount of $($resourceGroups.Count): $($rg.ResourceGroupName)" -PercentComplete ([math]::Round(($rgCount / $resourceGroups.Count) * 100, 1))
                
                try {
                    $cosmosAccountsInRG = Get-AzCosmosDBAccount -ResourceGroupName $rg.ResourceGroupName -ErrorAction SilentlyContinue
                    if ($cosmosAccountsInRG) {
                        $allCosmosAccounts += $cosmosAccountsInRG | Add-Member -NotePropertyName "ResourceGroupName" -NotePropertyValue $rg.ResourceGroupName -PassThru
                    }
                } catch {
                    Write-Error "Unable to collect CosmosDB information for Resource Group $($rg.ResourceGroupName) in subscription: $($sub.Name)"
                    Write-Error "Error: $_"
                    Continue
                }
            }
            
            Write-Progress -Id 8 -Activity "Scanning Resource Groups for CosmosDB" -Completed
            
            if ($allCosmosAccounts -and $allCosmosAccounts.Count -gt 0) {
                $cosmosCount = 0
                foreach ($cosmosAccount in $allCosmosAccounts) {
                    $cosmosCount++
                    $cosmosPercentComplete = [math]::Round(($cosmosCount / $allCosmosAccounts.Count) * 100, 1)
                    Write-Progress -Id 9 -ParentId 1 -Activity "Processing CosmosDB Accounts" -Status "Processing CosmosDB $cosmosCount of $($allCosmosAccounts.Count) - $cosmosPercentComplete% complete" -PercentComplete $cosmosPercentComplete
                    
                    try {
                        # Build CosmosDB object following the reference file pattern
                        $cosmosObj = [ordered]@{
                            "Subscription" = $sub.Name
                            "ResourceGroupName" = $cosmosAccount.ResourceGroupName
                            "Name" = $cosmosAccount.Name
                            "Location" = $cosmosAccount.Location
                            "Id" = $cosmosAccount.Id
                            "Kind" = $cosmosAccount.Kind
                            "InstanceId" = $cosmosAccount.InstanceId
                            "BackupPolicyBackupIntervalInMinutes" = $cosmosAccount.BackupPolicy.BackupIntervalInMinutes
                            "BackupPolicyBackupRetentionIntervalInHours" = $cosmosAccount.BackupPolicy.BackupRetentionIntervalInHours
                            "BackupPolicyBackupType" = $cosmosAccount.BackupPolicy.BackupType
                            "BackupPolicyBackupStorageRedundancy" = $cosmosAccount.BackupPolicy.BackupStorageRedundancy
                            "MinimalTlsVersion" = $cosmosAccount.MinimalTlsVersion
                        }
                        
                        # Get metrics following the reference file pattern
                        $id = $cosmosAccount.Id
                        
                        # Document Count
                        try {
                            $documentCountMetric = (Get-AzMetric -WarningAction SilentlyContinue -ResourceId $id -MetricName DocumentCount -AggregationType Maximum -StartTime (Get-Date).AddHours(-1)).Data.Maximum | Select-Object -Last 1
                            $cosmosObj.Add("DocumentCount", $documentCountMetric)
                        } catch {
                            $cosmosObj.Add("DocumentCount", $null)
                        }
                        
                        # Data Usage
                        try {
                            $dataUsageMetric = (Get-AzMetric -WarningAction SilentlyContinue -ResourceId $id -MetricName DataUsage -AggregationType Maximum -StartTime (Get-Date).AddHours(-1)).Data.Maximum | Select-Object -Last 1
                            $cosmosObj.Add("DataUsage", $dataUsageMetric)
                            # Convert DataUsage from bytes to GB
                            $dataUsageGB = if ($dataUsageMetric -ne $null -and $dataUsageMetric -ne '') { [math]::Round($dataUsageMetric / 1000000000, 4) } else { $null }
                            $cosmosObj.Add("DataUsageGB", $dataUsageGB)
                        } catch {
                            $cosmosObj.Add("DataUsage", $null)
                            $cosmosObj.Add("DataUsageGB", $null)
                        }
                        
                        # Physical Partition Size Info
                        try {
                            $partitionSizeMetric = (Get-AzMetric -WarningAction SilentlyContinue -ResourceId $id -MetricName PhysicalPartitionSizeInfo -AggregationType Maximum -StartTime (Get-Date).AddHours(-1)).Data.Maximum | Select-Object -Last 1
                            $cosmosObj.Add("PhysicalPartitionSizeInfo", $partitionSizeMetric)
                        } catch {
                            $cosmosObj.Add("PhysicalPartitionSizeInfo", $null)
                        }
                        
                        # Physical Partition Count
                        try {
                            $partitionCountMetric = (Get-AzMetric -WarningAction SilentlyContinue -ResourceId $id -MetricName PhysicalPartitionCount -AggregationType Maximum -StartTime (Get-Date).AddHours(-1)).Data.Maximum | Select-Object -Last 1
                            $cosmosObj.Add("PhysicalPartitionCount", $partitionCountMetric)
                        } catch {
                            $cosmosObj.Add("PhysicalPartitionCount", $null)
                        }
                        
                        # Index Usage
                        try {
                            $indexUsageMetric = (Get-AzMetric -WarningAction SilentlyContinue -ResourceId $id -MetricName IndexUsage -AggregationType Maximum -StartTime (Get-Date).AddHours(-1)).Data.Maximum | Select-Object -Last 1
                            $cosmosObj.Add("IndexUsage", $indexUsageMetric)
                        } catch {
                            $cosmosObj.Add("IndexUsage", $null)
                        }
                        
                        $CosmosDBs += New-Object -TypeName PSObject -Property $cosmosObj
                        Write-Verbose "Added CosmosDB account $($cosmosAccount.Name)"
                    } catch {
                        Write-Warning "Error processing CosmosDB account $($cosmosAccount.Name): $($_.Exception.Message)"
                        
                        # Create minimal object on error
                        $cosmosObj = [ordered]@{
                            "Subscription" = $sub.Name
                            "ResourceGroupName" = $cosmosAccount.ResourceGroupName
                            "Name" = $cosmosAccount.Name
                            "Location" = $cosmosAccount.Location
                            "Id" = $cosmosAccount.Id
                            "Kind" = $cosmosAccount.Kind
                            "Error" = $_.Exception.Message
                        }
                        $CosmosDBs += New-Object -TypeName PSObject -Property $cosmosObj
                    }
                }
                Write-Progress -Id 9 -ParentId 1 -Activity "Processing CosmosDB Accounts" -Completed
            } else {
                Write-Host "No CosmosDB accounts found in subscription $($sub.Name)" -ForegroundColor Yellow
            }
        } catch {
            Write-Warning "Error processing CosmosDB accounts in subscription $($sub.Name): $($_.Exception.Message)"
        }
    }

    # AKS Clusters
    if ($Selected.AKS) {
        try {
            $AKSClustersFromAzure = Get-AzAksCluster
            
            if ($AKSClustersFromAzure) {
                $aksCount = 0
                foreach ($cluster in $AKSClustersFromAzure) {
                    $aksCount++
                    $aksPercentComplete = [math]::Round(($aksCount / $AKSClustersFromAzure.Count) * 100, 1)
                    Write-Progress -Id 9 -ParentId 1 -Activity "Processing AKS Clusters" -Status "Processing cluster $aksCount of $($AKSClustersFromAzure.Count) - $aksPercentComplete% complete" -PercentComplete $aksPercentComplete
                    
                    try {
                        # Get resource group name - handle different possible property names
                        $resourceGroupName = $null
                        if ($cluster.ResourceGroupName) {
                            $resourceGroupName = $cluster.ResourceGroupName
                        } elseif ($cluster.ResourceGroup) {
                            $resourceGroupName = $cluster.ResourceGroup
                        } elseif ($cluster.Id) {
                            # Extract from resource ID: /subscriptions/{sub-id}/resourceGroups/{rg-name}/...
                            $resourceGroupName = ($cluster.Id -split '/')[4]
                        }
                        
                        if (-not $resourceGroupName) {
                            Write-Warning "Could not determine resource group for AKS cluster $($cluster.Name). Skipping persistent volume info."
                            $pvInfo = @{
                                PersistentVolumes = @()
                                PersistentVolumeClaims = @()
                                TotalCapacityGB = 0
                                TotalVolumeCount = 0
                                AccessError = "Could not determine resource group"
                            }
                        } else {
                            # Get persistent volume information
                            $pvInfo = Get-AKSPersistentVolumeInfo -ClusterName $cluster.Name -ResourceGroupName $resourceGroupName -SubscriptionId $sub.Id
                        }
                        
                        # Add PVs and PVCs to global arrays only if access was successful
                        if (-not $pvInfo.AccessError) {
                            $AKSPersistentVolumes += $pvInfo.PersistentVolumes
                            $AKSPersistentVolumeClaims += $pvInfo.PersistentVolumeClaims
                            Write-Host "  Collected $($pvInfo.TotalVolumeCount) PVs and $($pvInfo.TotalPVCCount) PVCs from cluster $($cluster.Name)" -ForegroundColor Green
                        } else {
                            Write-Warning "Skipping PV/PVC collection for cluster $($cluster.Name) due to access error: $($pvInfo.AccessError)"
                        }
                        
                        $AKSCluster = [PSCustomObject]@{
                            ClusterName = $cluster.Name
                            Region = $cluster.Location
                            Subscription = $sub.Name
                            ResourceGroup = $resourceGroupName
                            PersistentVolumeCount = if ($pvInfo.AccessError) { $null } else { $pvInfo.TotalVolumeCount }
                            PersistentVolumeClaimCount = if ($pvInfo.AccessError) { $null } else { $pvInfo.TotalPVCCount }
                            PersistentVolumeCapacityGB = if ($pvInfo.AccessError) { $null } else { [math]::Round($pvInfo.TotalCapacityGB, 2) }
                            PersistentVolumeAccessError = $pvInfo.AccessError
                        }
                        
                        $AKSClusters += $AKSCluster
                        Write-Verbose "Added AKS cluster $($cluster.Name) with $($pvInfo.TotalVolumeCount) persistent volumes"
                        
                    } catch {
                        Write-Warning "Error processing AKS cluster $($cluster.Name): $($_.Exception.Message)"
                        
                        # Get resource group name for error object
                        $resourceGroupName = $null
                        if ($cluster.ResourceGroupName) {
                            $resourceGroupName = $cluster.ResourceGroupName
                        } elseif ($cluster.ResourceGroup) {
                            $resourceGroupName = $cluster.ResourceGroup
                        } elseif ($cluster.Id) {
                            $resourceGroupName = ($cluster.Id -split '/')[4]
                        }
                        
                        # Create minimal object on error
                        $AKSCluster = [PSCustomObject]@{
                            Subscription = $sub.Name
                            ResourceGroup = $resourceGroupName
                            ClusterName = $cluster.Name
                            Location = $cluster.Location
                            Error = $_.Exception.Message
                        }
                        $AKSClusters += $AKSCluster
                    }
                }
                Write-Progress -Id 9 -ParentId 1 -Activity "Processing AKS Clusters" -Completed
            } else {
                Write-Host "No AKS clusters found in subscription $($sub.Name)" -ForegroundColor Yellow
            }
        } catch {
            Write-Warning "Error processing AKS clusters in subscription $($sub.Name): $($_.Exception.Message)"
        }
    }
}  

# Complete subscription progress
Write-Progress -Id 1 -Activity "Processing Azure Subscriptions" -Completed  
Write-Host "`n=== All Subscriptions Processed Successfully ===" -ForegroundColor Green
if ($Selected.VM) { Write-Host "Total VMs found: $($VMs.Count)" -ForegroundColor Cyan }
if ($Selected.STORAGE) { Write-Host "Total Storage Accounts found: $($StorageAccounts.Count)" -ForegroundColor Cyan }
if ($Selected.FILESHARE) { Write-Host "Total File Shares found: $($FileShares.Count)" -ForegroundColor Cyan }
if ($Selected.NETAPP) { Write-Host "Total NetApp Volumes found: $($NetAppVolumes.Count)" -ForegroundColor Cyan }
if ($Selected.SQL) { Write-Host "Total SQL Managed Instances found: $($SqlInstancesInventory.Count)" -ForegroundColor Cyan }
if ($Selected.SQL) { Write-Host "Total MySQL Servers found: $($MySQLServers.Count)" -ForegroundColor Cyan }
if ($Selected.SQL) { Write-Host "Total PostgreSQL Servers found: $($PostgreSQLServers.Count)" -ForegroundColor Cyan }
if ($Selected.SQL) { Write-Host "Total Azure SQL Servers found: $($SqlDbInventory | Select-Object -ExpandProperty Server | Sort-Object -Unique | Measure-Object).Count" -ForegroundColor Cyan }
if ($Selected.COSMOS) { Write-Host "Total CosmosDB Accounts found: $($CosmosDBs.Count)" -ForegroundColor Cyan }
if ($Selected.AKS) { Write-Host "Total AKS Clusters found: $($AKSClusters.Count)" -ForegroundColor Cyan }
if ($Selected.AKS) { Write-Host "Total AKS Persistent Volumes found: $($AKSPersistentVolumes.Count)" -ForegroundColor Cyan }
if ($Selected.AKS) { Write-Host "Total AKS Persistent Volume Claims found: $($AKSPersistentVolumeClaims.Count)" -ForegroundColor Cyan }
if ($Selected.CLOUDCONFIG) { Write-Host "Total CloudConfig resources found: $($CloudConfigResources.Count)" -ForegroundColor Cyan }

# Write all resources to CSV files
Write-Progress -Id 5 -Activity "Generating Output Files" -Status "Writing CSV files..." -PercentComplete 0

if ($Selected.VM -and $VMs.Count) { 
    Write-Progress -Id 5 -Activity "Generating Output Files" -Status "Writing VMs CSV..." -PercentComplete 25
    $VMs | Export-Csv (Join-Path $outdir "azure_vm_info_$dateStr.csv") -NoTypeInformation
    Write-Host "azure_vm_info_$dateStr.csv file has been written to $outdir" -ForegroundColor Cyan
}
if ($Selected.STORAGE -and $StorageAccounts.Count) { 
    Write-Progress -Id 5 -Activity "Generating Output Files" -Status "Writing Storage Accounts CSV..." -PercentComplete 50
    $StorageAccounts | Export-Csv (Join-Path $outdir "azure_storage_accounts_info_$dateStr.csv") -NoTypeInformation 
    Write-Host "azure_storage_accounts_info_$dateStr.csv file has been written to $outdir" -ForegroundColor Cyan
}
if ($Selected.FILESHARE -and $FileShares.Count) { 
    Write-Progress -Id 5 -Activity "Generating Output Files" -Status "Writing File Shares CSV..." -PercentComplete 60
    $FileShares | Export-Csv (Join-Path $outdir "azure_file_shares_info_$dateStr.csv") -NoTypeInformation 
    Write-Host "azure_file_shares_info_$dateStr.csv file has been written to $outdir" -ForegroundColor Cyan
}
if ($Selected.NETAPP -and $NetAppVolumes.Count) { 
    Write-Progress -Id 5 -Activity "Generating Output Files" -Status "Writing NetApp Files CSV..." -PercentComplete 70
    $NetAppVolumes | Export-Csv (Join-Path $outdir "azure_netapp_volumes_info_$dateStr.csv") -NoTypeInformation 
    Write-Host "azure_netapp_volumes_info_$dateStr.csv file has been written to $outdir" -ForegroundColor Cyan
}
if ($Selected.SQL -and $SqlInstancesInventory.Count) { 
    Write-Progress -Id 5 -Activity "Generating Output Files" -Status "Writing SQL Instances CSV..." -PercentComplete 75
    $SqlInstancesInventory | Export-Csv (Join-Path $outdir "azure_sql_managed_instances_$dateStr.csv") -NoTypeInformation 
    Write-Host "azure_sql_managed_instances_$dateStr.csv file has been written to $outdir" -ForegroundColor Cyan
}
if ($Selected.SQL -and $SqlDbInventory.Count) {
    Write-Progress -Id 5 -Activity "Generating Output Files" -Status "Writing SQL Databases CSV..." -PercentComplete 80
    $SqlDbInventory | Export-Csv (Join-Path $outdir "azure_sql_databases_inventory_$dateStr.csv") -NoTypeInformation
    Write-Host "azure_sql_databases_inventory_$dateStr.csv file has been written to $outdir" -ForegroundColor Cyan
}
if ($Selected.SQL -and $SqlMIDbInventory.Count) {
    Write-Progress -Id 5 -Activity "Generating Output Files" -Status "Writing SQL MI Databases CSV..." -PercentComplete 82
    $SqlMIDbInventory | Export-Csv (Join-Path $outdir "azure_sql_mi_databases_$dateStr.csv") -NoTypeInformation
    Write-Host "azure_sql_mi_databases_$dateStr.csv file has been written to $outdir" -ForegroundColor Cyan
}
if ($Selected.COSMOS -and $CosmosDBs.Count) {
    Write-Progress -Id 5 -Activity "Generating Output Files" -Status "Writing CosmosDB CSV..." -PercentComplete 85
    $CosmosDBs | Export-Csv (Join-Path $outdir "azure_cosmosdb_accounts_$dateStr.csv") -NoTypeInformation
    Write-Host "azure_cosmosdb_accounts_$dateStr.csv file has been written to $outdir" -ForegroundColor Cyan
}
if ($Selected.SQL -and $MySQLServers.Count) {
    Write-Progress -Id 5 -Activity "Generating Output Files" -Status "Writing MySQL CSV..." -PercentComplete 90
    $MySQLServers | Export-Csv (Join-Path $outdir "azure_mysql_servers_$dateStr.csv") -NoTypeInformation
    Write-Host "azure_mysql_servers_$dateStr.csv file has been written to $outdir" -ForegroundColor Cyan
}
if ($Selected.SQL -and $PostgreSQLServers.Count) {
    Write-Progress -Id 5 -Activity "Generating Output Files" -Status "Writing PostgreSQL CSV..." -PercentComplete 92
    $PostgreSQLServers | Export-Csv (Join-Path $outdir "azure_postgresql_servers_$dateStr.csv") -NoTypeInformation
    Write-Host "azure_postgresql_servers_$dateStr.csv file has been written to $outdir" -ForegroundColor Cyan
}
if ($Selected.AKS -and $AKSClusters.Count) {
    Write-Progress -Id 5 -Activity "Generating Output Files" -Status "Writing AKS Clusters CSV..." -PercentComplete 94
    $AKSClusters | Export-Csv (Join-Path $outdir "azure_aks_clusters_$dateStr.csv") -NoTypeInformation
    Write-Host "azure_aks_clusters_$dateStr.csv file has been written to $outdir" -ForegroundColor Cyan
}
if ($Selected.AKS -and $AKSPersistentVolumes.Count) {
    Write-Progress -Id 5 -Activity "Generating Output Files" -Status "Writing AKS Persistent Volumes CSV..." -PercentComplete 96
    $AKSPersistentVolumes | Export-Csv (Join-Path $outdir "azure_aks_persistent_volumes_$dateStr.csv") -NoTypeInformation
    Write-Host "azure_aks_persistent_volumes_$dateStr.csv file has been written to $outdir" -ForegroundColor Cyan
}
if ($Selected.AKS -and $AKSPersistentVolumeClaims.Count) {
    Write-Progress -Id 5 -Activity "Generating Output Files" -Status "Writing AKS Persistent Volume Claims CSV..." -PercentComplete 98
    $AKSPersistentVolumeClaims | Export-Csv (Join-Path $outdir "azure_aks_persistent_volume_claims_$dateStr.csv") -NoTypeInformation
    Write-Host "azure_aks_persistent_volume_claims_$dateStr.csv file has been written to $outdir" -ForegroundColor Cyan
}
if ($Selected.CLOUDCONFIG) {
    foreach ($definition in $CloudConfigResourceDefinitions) {
        $typeResources = @(
            $CloudConfigResources |
                Where-Object { $_.ResourceType -eq $definition.Name } |
                Sort-Object Subscription, ResourceGroup, ResourceName
        )
        if ($typeResources.Count -gt 0) {
            $fileName = "azure_cloudconfig_$($definition.Name)_$dateStr.csv"
            $typeResources | Export-Csv -LiteralPath (Join-Path $outdir $fileName) -NoTypeInformation
            Write-Host "$fileName file has been written to $outdir" -ForegroundColor Cyan
        }
    }
}

# Create comprehensive summary CSV  
$summaryRows = @()  

# Add overall resource type counts first
foreach ($k in $ResourceTypeMap.Keys) { 
    if ($Selected[$k]) {  
        # Calculate total disk size for VMs or storage capacity for Storage Accounts
        $Subscription = "All"
        $ResourceType = ""
        $totalSize = 0
        $totalSizeTB = 0
        $totalSizeTiB = 0
        $count = 0
        
        if ($k -eq "VM" -and $VMs.Count -gt 0) {
            $ResourceType = "VM"
            $count = $VMs.Count
            $totalSize = ($VMs | Measure-Object -Property VMDiskSizeGB -Sum).Sum
            if ($totalSize -eq $null) { $totalSize = 0 }
            $totalSizeTB = [math]::Round($totalSize / 1000, 4)
            $totalSizeTiB = [math]::Round($totalSize / 1024, 4)
        } elseif ($k -eq "STORAGE" -and $StorageAccounts.Count -gt 0) {
            $totalBlobCount = ($StorageAccounts | Measure-Object -Property BlobCount -Sum).Sum
            if ($totalBlobCount -eq $null) { $totalBlobCount = 0 }
            $ResourceType = "Storage Account (Total Blobs: $totalBlobCount)"
            $count = $StorageAccounts.Count
            $totalCapacityBytes = ($StorageAccounts | Measure-Object -Property UsedCapacityBytes -Sum).Sum
            if ($totalCapacityBytes -eq $null) { $totalCapacityBytes = 0 }
            $totalSize = [math]::round(($totalCapacityBytes / 1000000000), 2)  # Convert bytes to GB
            $totalSizeTB = [math]::Round($totalCapacityBytes / 1000000000000, 4)  # Convert bytes to TB
            $totalSizeTiB = [math]::Round($totalCapacityBytes / 1099511627776, 4)  # Convert bytes to TiB
        } elseif ($k -eq "FILESHARE" -and $FileShares.Count -gt 0) {
            $ResourceType = "File Share"
            $count = $FileShares.Count
            $totalCapacityBytes = ($FileShares | Measure-Object -Property UsedCapacityBytes -Sum).Sum
            if ($totalCapacityBytes -eq $null) { $totalCapacityBytes = 0 }
            $totalSize = [math]::round(($totalCapacityBytes / 1000000000), 2)  # Convert bytes to GB
            $totalSizeTB = [math]::Round($totalCapacityBytes / 1000000000000, 4)  # Convert bytes to TB
            $totalSizeTiB = [math]::Round($totalCapacityBytes / 1099511627776, 4)  # Convert bytes to TiB
        } elseif ($k -eq "NETAPP" -and $NetAppVolumes.Count -gt 0) {
            $ResourceType = "NetApp Files Volume"
            $count = $NetAppVolumes.Count
            $totalCapacityBytes = ($NetAppVolumes | Measure-Object -Property UsedCapacityBytes -Sum).Sum
            if ($totalCapacityBytes -eq $null) { $totalCapacityBytes = 0 }
            $totalSize = [math]::round(($totalCapacityBytes / 1000000000), 2)  # Convert bytes to GB
            $totalSizeTB = [math]::Round($totalCapacityBytes / 1000000000000, 4)  # Convert bytes to TB
            $totalSizeTiB = [math]::Round($totalCapacityBytes / 1099511627776, 4)  # Convert bytes to TiB
        } elseif ($k -eq "SQL") {
            # Handle SQL Managed Instances and SQL Databases separately
            
            # Add SQL Managed Instances if any exist
            if ($SqlInstancesInventory.Count -gt 0) {
                $ResourceType = "SQL Managed Instances"
                $count = $SqlInstancesInventory.Count
                $totalStorageUsed = ($SqlInstancesInventory | Measure-Object -Property StorageUsedGB -Sum).Sum
                if ($totalStorageUsed -eq $null) { $totalStorageUsed = 0 }
                $totalSize = [math]::Round($totalStorageUsed, 2)
                $totalSizeTB = [math]::Round($totalSize / 1000, 4)
                $totalSizeTiB = [math]::Round($totalSize / 1024, 4)
                
                # Add SQL Managed Instances summary row
                $summaryRows += [PSCustomObject]@{ 
                    Subscription = "All"
                    ResourceType = $ResourceType
                    Region = "All"
                    Count = $count
                    TotalSizeGB = $totalSize
                    TotalSizeTB = $totalSizeTB
                    TotalSizeTiB = $totalSizeTiB
                }
            }
            
            # Add SQL Databases if any exist
            if ($SqlDbInventory.Count -gt 0) {
                $ResourceType = "SQL Databases"
                $count = $SqlDbInventory.Count
                $totalDbMaxSize = ($SqlDbInventory | Measure-Object -Property MaxSizeGB -Sum).Sum
                if ($totalDbMaxSize -eq $null) { $totalDbMaxSize = 0 }
                $totalSize = [math]::Round($totalDbMaxSize, 2)
                $totalSizeTB = [math]::Round($totalSize / 1000, 4)
                $totalSizeTiB = [math]::Round($totalSize / 1024, 4)
                
                # Add SQL Databases summary row
                $summaryRows += [PSCustomObject]@{ 
                    Subscription = "All"
                    ResourceType = $ResourceType
                    Region = "All"
                    Count = $count
                    TotalSizeGB = $totalSize
                    TotalSizeTB = $totalSizeTB
                    TotalSizeTiB = $totalSizeTiB
                }
            }
            
            # Add MySQL Servers if any exist
            if ($MySQLServers.Count -gt 0) {
                $ResourceType = "MySQL Servers"
                $count = $MySQLServers.Count
                # Calculate total storage from StorageGB field
                $totalStorageGB = 0
                foreach ($mysql in $MySQLServers) {
                    if ($mysql.StorageUsedGB -ne $null -and $mysql.StorageUsedGB -ne '') {
                        $totalStorageGB += [double]$mysql.StorageUsedGB
                    }
                }
                $totalSize = [math]::Round($totalStorageGB, 2)
                $totalSizeTB = [math]::Round($totalSize / 1000, 4)
                $totalSizeTiB = [math]::Round($totalSize / 1024, 4)
                
                # Add MySQL Servers summary row
                $summaryRows += [PSCustomObject]@{ 
                    Subscription = "All"
                    ResourceType = $ResourceType
                    Region = "All"
                    Count = $count
                    TotalSizeGB = $totalSize
                    TotalSizeTB = $totalSizeTB
                    TotalSizeTiB = $totalSizeTiB
                }
            }
            
            # Add PostgreSQL Servers if any exist
            if ($PostgreSQLServers.Count -gt 0) {
                $ResourceType = "PostgreSQL Servers"
                $count = $PostgreSQLServers.Count
                # Calculate total storage from StorageGB field
                $totalStorageGB = 0
                foreach ($postgres in $PostgreSQLServers) {
                    if ($postgres.StorageUsedGB -ne $null -and $postgres.StorageUsedGB -ne '') {
                        $totalStorageGB += [double]$postgres.StorageUsedGB
                    }
                }
                $totalSize = [math]::Round($totalStorageGB, 2)
                $totalSizeTB = [math]::Round($totalSize / 1000, 4)
                $totalSizeTiB = [math]::Round($totalSize / 1024, 4)
                
                # Add PostgreSQL Servers summary row
                $summaryRows += [PSCustomObject]@{ 
                    Subscription = "All"
                    ResourceType = $ResourceType
                    Region = "All"
                    Count = $count
                    TotalSizeGB = $totalSize
                    TotalSizeTB = $totalSizeTB
                    TotalSizeTiB = $totalSizeTiB
                }
            }
            
            # Set count to 0 to prevent the normal summary row addition at the end
            $count = 0
        } elseif ($k -eq "COSMOS" -and $CosmosDBs.Count -gt 0) {
            $totalDatabases = ($CosmosDBs | Measure-Object -Property DatabaseCount -Sum).Sum
            if ($totalDatabases -eq $null) { $totalDatabases = 0 }
            $totalContainers = ($CosmosDBs | Measure-Object -Property ContainerCount -Sum).Sum
            if ($totalContainers -eq $null) { $totalContainers = 0 }
            $ResourceType = "CosmosDB"
            $count = $CosmosDBs.Count
            # Calculate total from DataUsage field (in bytes)
            $totalDataUsage = 0
            foreach ($cosmos in $CosmosDBs) {
                if ($cosmos.DataUsage -ne $null -and $cosmos.DataUsage -ne '') {
                    $totalDataUsage += [double]$cosmos.DataUsage
                }
            }
            $totalCapacityGB = if ($totalDataUsage -gt 0) { [math]::Round($totalDataUsage / 1000000000, 2) } else { 0 }
            $totalSize = $totalCapacityGB
            $totalSizeTB = if ($totalDataUsage -gt 0) { [math]::Round($totalDataUsage / 1000000000000, 4) } else { 0 }
            $totalSizeTiB = if ($totalDataUsage -gt 0) { [math]::Round($totalDataUsage / 1099511627776, 4) } else { 0 }
        } elseif ($k -eq "AKS" -and $AKSClusters.Count -gt 0) {
            $ResourceType = "AKS Clusters"
            $count = $AKSClusters.Count
            # Calculate total persistent volume storage
            $totalPVStorageGB = 0
            $totalPVs = 0
            $totalPVCs = 0
            foreach ($aks in $AKSClusters) {
                if ($aks.PersistentVolumeCapacityGB -and $aks.PersistentVolumeCapacityGB -ne '' -and $null -ne $aks.PersistentVolumeCapacityGB) {
                    $totalPVStorageGB += [double]$aks.PersistentVolumeCapacityGB
                }
                if ($aks.PersistentVolumeCount -and $aks.PersistentVolumeCount -ne '' -and $null -ne $aks.PersistentVolumeCount) {
                    $totalPVs += [int]$aks.PersistentVolumeCount
                }
                if ($aks.PersistentVolumeClaimCount -and $aks.PersistentVolumeClaimCount -ne '' -and $null -ne $aks.PersistentVolumeClaimCount) {
                    $totalPVCs += [int]$aks.PersistentVolumeClaimCount
                }
            }
            $ResourceType = "AKS Clusters (Total PVs: $totalPVs, PVCs: $totalPVCs)"
            $totalSize = [math]::Round($totalPVStorageGB, 2)
            $totalSizeTB = [math]::Round($totalPVStorageGB / 1000, 4)
            $totalSizeTiB = [math]::Round($totalPVStorageGB / 1024, 4)
        } elseif ($k -eq "CLOUDCONFIG" -and $CloudConfigResources.Count -gt 0) {
            foreach ($resourceTypeGroup in ($CloudConfigResources | Group-Object ResourceType)) {
                $summaryRows += [PSCustomObject]@{
                    Subscription = "All"
                    ResourceType = "CloudConfig: $($resourceTypeGroup.Name)"
                    Region = "All"
                    Count = $resourceTypeGroup.Count
                    TotalSizeGB = ""
                    TotalSizeTB = ""
                    TotalSizeTiB = ""
                }
            }
            $count = 0
        }
        
        # Only add summary row if we have resources of this type
        if ($count -gt 0) {
            $summaryRows += [PSCustomObject]@{ 
                Subscription = $Subscription
                ResourceType = $ResourceType
                Region = "All"
                Count = $count
                TotalSizeGB = $totalSize
                TotalSizeTB = $totalSizeTB
                TotalSizeTiB = $totalSizeTiB
            }
        }  
    }  
}

# Add gap after overall totals
$summaryRows += [PSCustomObject]@{ 
    Subscription = ""
    ResourceType = ""
    Region = ""
    Count = ""
    TotalSizeGB = ""
    TotalSizeTB = ""
    TotalSizeTiB = ""
}

# Add VM regional breakdown
if ($VMs.Count -and $Selected.VM) {
    # Add VM header with bracket formatting like Excel example
    
    $vmRegionalSummary = $VMs | Group-Object Region | ForEach-Object {
        $totalDiskSize = ($_.Group | Measure-Object -Property VMDiskSizeGB -Sum).Sum
        if ($totalDiskSize -eq $null) { $totalDiskSize = 0 }
        $totalDiskSizeTB = [math]::Round($totalDiskSize / 1000, 4)
        $totalDiskSizeTiB = [math]::Round($totalDiskSize / 1024, 4)
        [PSCustomObject]@{
            Subscription = "All"
            ResourceType = "VM"
            Region = $_.Name
            Count = $_.Count
            TotalSizeGB = $totalDiskSize
            TotalSizeTB = $totalDiskSizeTB
            TotalSizeTiB = $totalDiskSizeTiB
        }
    } | Sort-Object Region
    
    $summaryRows += $vmRegionalSummary
    
}

# Add Storage Account regional breakdown if selected
if ($StorageAccounts.Count -and $Selected.STORAGE) {
    # Add Storage header with bracket formatting like Excel example
    $storageRegionalSummary = $StorageAccounts | Group-Object Region | ForEach-Object {
        $totalCapacityBytes = ($_.Group | Measure-Object -Property UsedCapacityBytes -Sum).Sum
        if ($totalCapacityBytes -eq $null) { $totalCapacityBytes = 0 }
        $totalBlobCount = ($_.Group | Measure-Object -Property BlobCount -Sum).Sum
        if ($totalBlobCount -eq $null) { $totalBlobCount = 0 }
        $totalCapacityGB = [math]::round(($totalCapacityBytes / 1000000000), 2)  # Convert bytes to GB
        $totalCapacityTB = [math]::Round($totalCapacityBytes / 1000000000000, 4)  # Convert bytes to TB
        $totalCapacityTiB = [math]::Round($totalCapacityBytes / 1099511627776, 4)  # Convert bytes to TiB
        [PSCustomObject]@{
            Subscription = "All"
            ResourceType = "Storage Account (Total Blobs: $totalBlobCount)"
            Region = $_.Name
            Count = $_.Count
            TotalSizeGB = $totalCapacityGB
            TotalSizeTB = $totalCapacityTB
            TotalSizeTiB = $totalCapacityTiB
        }
    } | Sort-Object Region
    
    $summaryRows += $storageRegionalSummary  
}

# Add File Share regional breakdown if selected
if ($FileShares.Count -and $Selected.FILESHARE) {
    $fileShareRegionalSummary = $FileShares | Group-Object Region | ForEach-Object {
        $totalCapacityBytes = ($_.Group | Measure-Object -Property UsedCapacityBytes -Sum).Sum
        if ($totalCapacityBytes -eq $null) { $totalCapacityBytes = 0 }
        $totalCapacityGB = [math]::round(($totalCapacityBytes / 1000000000), 2)  # Convert bytes to GB
        $totalCapacityTB = [math]::Round($totalCapacityBytes / 1000000000000, 4)  # Convert bytes to TB
        $totalCapacityTiB = [math]::Round($totalCapacityBytes / 1099511627776, 4)  # Convert bytes to TiB
        [PSCustomObject]@{
            Subscription = "All"
            ResourceType = "File Share"
            Region = $_.Name
            Count = $_.Count
            TotalSizeGB = $totalCapacityGB
            TotalSizeTB = $totalCapacityTB
            TotalSizeTiB = $totalCapacityTiB
        }
    } | Sort-Object Region
    
    $summaryRows += $fileShareRegionalSummary  
}

# Add NetApp Files regional breakdown if selected
if ($NetAppVolumes.Count -and $Selected.NETAPP) {
    $netAppRegionalSummary = $NetAppVolumes | Group-Object Region | ForEach-Object {
        $totalCapacityBytes = ($_.Group | Measure-Object -Property UsedCapacityBytes -Sum).Sum
        if ($totalCapacityBytes -eq $null) { $totalCapacityBytes = 0 }
        $totalCapacityGB = [math]::round(($totalCapacityBytes / 1000000000), 2)  # Convert bytes to GB
        $totalCapacityTB = [math]::Round($totalCapacityBytes / 1000000000000, 4)  # Convert bytes to TB
        $totalCapacityTiB = [math]::Round($totalCapacityBytes / 1099511627776, 4)  # Convert bytes to TiB
        [PSCustomObject]@{
            Subscription = "All"
            ResourceType = "NetApp Files Volume"
            Region = $_.Name
            Count = $_.Count
            TotalSizeGB = $totalCapacityGB
            TotalSizeTB = $totalCapacityTB
            TotalSizeTiB = $totalCapacityTiB
        }
    } | Sort-Object Region
    
    $summaryRows += $netAppRegionalSummary  
}

# Add SQL Managed Instances regional breakdown if selected
if ($SqlInstancesInventory.Count -and $Selected.SQL) {
    $sqlMIRegionalSummary = $SqlInstancesInventory | Group-Object Region | ForEach-Object {
        $totalStorageUsed = ($_.Group | Measure-Object -Property StorageUsedGB -Sum).Sum
        if ($totalStorageUsed -eq $null) { $totalStorageUsed = 0 }
        $totalStorageTB = [math]::Round($totalStorageUsed / 1000, 4)
        $totalStorageTiB = [math]::Round($totalStorageUsed / 1024, 4)
        [PSCustomObject]@{
            Subscription = "All"
            ResourceType = "SQL Managed Instances"
            Region = $_.Name
            Count = $_.Count
            TotalSizeGB = [math]::Round($totalStorageUsed, 2)
            TotalSizeTB = $totalStorageTB
            TotalSizeTiB = $totalStorageTiB
        }
    } | Sort-Object Region

    $summaryRows += $sqlMIRegionalSummary
}

# Add SQL Databases regional breakdown if selected
if ($SqlDbInventory.Count -and $Selected.SQL) {
    $sqlDBRegionalSummary = $SqlDbInventory | Group-Object Region | ForEach-Object {
        $totalMaxSize = ($_.Group | Measure-Object -Property MaxSizeGB -Sum).Sum
        if ($totalMaxSize -eq $null) { $totalMaxSize = 0 }
        $totalSizeTB = [math]::Round($totalMaxSize / 1000, 4)
        $totalSizeTiB = [math]::Round($totalMaxSize / 1024, 4)
        [PSCustomObject]@{
            Subscription = "All"
            ResourceType = "SQL Databases"
            Region = $_.Name
            Count = $_.Count
            TotalSizeGB = [math]::Round($totalMaxSize, 2)
            TotalSizeTB = $totalSizeTB
            TotalSizeTiB = $totalSizeTiB
        }
    } | Sort-Object Region

    $summaryRows += $sqlDBRegionalSummary
}

# Add CosmosDB regional breakdown if selected
if ($CosmosDBs.Count -gt 0 -and $Selected.COSMOS) {
    $cosmosRegionalSummary = $CosmosDBs | Group-Object Location | ForEach-Object {
        $totalDataUsage = 0
        foreach ($cosmos in $_.Group) {
            if ($cosmos.DataUsage -ne $null -and $cosmos.DataUsage -ne '') {
                $totalDataUsage += [double]$cosmos.DataUsage
            }
        }
        $totalStorageGB = if ($totalDataUsage -gt 0) { [math]::Round($totalDataUsage / 1000000000, 4) } else { 0 }
        $totalStorageTB = if ($totalDataUsage -gt 0) { [math]::Round($totalDataUsage / 1000000000000, 4) } else { 0 }
        $totalStorageTiB = if ($totalDataUsage -gt 0) { [math]::Round($totalDataUsage / 1099511627776, 4) } else { 0 }
        [PSCustomObject]@{
            Subscription = "All"
            ResourceType = "CosmosDB"
            Region = $_.Name
            Count = $_.Count
            TotalSizeGB = $totalStorageGB
            TotalSizeTB = $totalStorageTB
            TotalSizeTiB = $totalStorageTiB
        }
    } | Sort-Object Region

    $summaryRows += $cosmosRegionalSummary
}

# Add MySQL regional breakdown if selected
if ($MySQLServers.Count -gt 0 -and $Selected.SQL) {
    $mysqlRegionalSummary = $MySQLServers | Group-Object Location | ForEach-Object {
        $totalStorageUsedGB = 0
        foreach ($mysql in $_.Group) {
            if ($mysql.StorageUsedGB -ne $null -and $mysql.StorageUsedGB -ne '') {
                $totalStorageUsedGB += [double]$mysql.StorageUsedGB
            }
        }
        $totalStorageTB = if ($totalStorageUsedGB -gt 0) { [math]::Round($totalStorageUsedGB / 1000, 4) } else { 0 }
        $totalStorageTiB = if ($totalStorageUsedGB -gt 0) { [math]::Round($totalStorageUsedGB / 1024, 4) } else { 0 }
        [PSCustomObject]@{
            Subscription = "All"
            ResourceType = "MySQL Servers"
            Region = $_.Name
            Count = $_.Count
            TotalSizeGB = [math]::Round($totalStorageUsedGB, 4)
            TotalSizeTB = $totalStorageTB
            TotalSizeTiB = $totalStorageTiB
        }
    } | Sort-Object Region

    $summaryRows += $mysqlRegionalSummary
}

# Add PostgreSQL regional breakdown if selected
if ($PostgreSQLServers.Count -gt 0 -and $Selected.SQL) {
    $postgresRegionalSummary = $PostgreSQLServers | Group-Object Location | ForEach-Object {
        $totalStorageUsedGB = 0
        foreach ($postgres in $_.Group) {
            if ($postgres.StorageUsedGB -ne $null -and $postgres.StorageUsedGB -ne '') {
                $totalStorageUsedGB += [double]$postgres.StorageUsedGB
            }
        }
        $totalStorageTB = if ($totalStorageUsedGB -gt 0) { [math]::Round($totalStorageUsedGB / 1000, 4) } else { 0 }
        $totalStorageTiB = if ($totalStorageUsedGB -gt 0) { [math]::Round($totalStorageUsedGB / 1024, 4) } else { 0 }
        [PSCustomObject]@{
            Subscription = "All"
            ResourceType = "PostgreSQL Servers"
            Region = $_.Name
            Count = $_.Count
            TotalSizeGB = [math]::Round($totalStorageUsedGB, 4)
            TotalSizeTB = $totalStorageTB
            TotalSizeTiB = $totalStorageTiB
        }
    } | Sort-Object Region

    $summaryRows += $postgresRegionalSummary
}

# Add AKS regional breakdown if selected
if ($AKSClusters.Count -gt 0 -and $Selected.AKS) {
    $aksRegionalSummary = $AKSClusters | Group-Object Region | ForEach-Object {
        $totalPVStorageGB = 0
        $totalPVs = 0
        $totalPVCs = 0
        foreach ($aks in $_.Group) {
            if ($aks.PersistentVolumeCapacityGB -and $aks.PersistentVolumeCapacityGB -ne '' -and $null -ne $aks.PersistentVolumeCapacityGB) {
                $totalPVStorageGB += [double]$aks.PersistentVolumeCapacityGB
            }
            if ($aks.PersistentVolumeCount -and $aks.PersistentVolumeCount -ne '' -and $null -ne $aks.PersistentVolumeCount) {
                $totalPVs += [int]$aks.PersistentVolumeCount
            }
            if ($aks.PersistentVolumeClaimCount -and $aks.PersistentVolumeClaimCount -ne '' -and $null -ne $aks.PersistentVolumeClaimCount) {
                $totalPVCs += [int]$aks.PersistentVolumeClaimCount
            }
        }
        $totalStorageTB = if ($totalPVStorageGB -gt 0) { [math]::Round($totalPVStorageGB / 1000, 4) } else { 0 }
        $totalStorageTiB = if ($totalPVStorageGB -gt 0) { [math]::Round($totalPVStorageGB / 1024, 4) } else { 0 }
        [PSCustomObject]@{
            Subscription = "All"
            ResourceType = "AKS Clusters (PVs: $totalPVs, PVCs: $totalPVCs)"
            Region = $_.Name
            Count = $_.Count
            TotalSizeGB = [math]::Round($totalPVStorageGB, 4)
            TotalSizeTB = $totalStorageTB
            TotalSizeTiB = $totalStorageTiB
        }
    } | Sort-Object Region

    $summaryRows += $aksRegionalSummary
}

if ($CloudConfigResources.Count -gt 0 -and $Selected.CLOUDCONFIG) {
    $cloudConfigRegionalSummary = $CloudConfigResources |
        Group-Object ResourceType, Region |
        ForEach-Object {
            $first = $_.Group[0]
            [PSCustomObject]@{
                Subscription = "All"
                ResourceType = "CloudConfig: $($first.ResourceType)"
                Region = $first.Region
                Count = $_.Count
                TotalSizeGB = ""
                TotalSizeTB = ""
                TotalSizeTiB = ""
            }
        } |
        Sort-Object ResourceType, Region
    $summaryRows += $cloudConfigRegionalSummary
}

# Add gap after overall summary
$summaryRows += [PSCustomObject]@{ 
    ResourceType = ""
    Region = $null
    Count = $null
    TotalSizeGB = $null
    TotalSizeTB = $null
    TotalSizeTiB = $null
}

# Add subscription-level summaries header
$summaryRows += [PSCustomObject]@{ 
    Subscription = "[ Subscription level Summary ]"
    ResourceType = ""
    Region = ""
    Count = ""
    TotalSizeGB = ""
    TotalSizeTB = ""
    TotalSizeTiB = ""
}

# Loop through each subscription we already processed
foreach ($sub in $subs) {
    $subscriptionName = $sub.Name
    # Add subscription header
    $summaryRows += [PSCustomObject]@{ 
        Subscription = $subscriptionName
        ResourceType = ""
        Region = ""
        Count = ""
        TotalSizeGB = ""
        TotalSizeTB = ""
        TotalSizeTiB = ""
    }
    
    # Process VMs for this subscription
    if ($Selected.VM) {
        $subscriptionVMs = $VMs | Where-Object { $_.Subscription -eq $subscriptionName }
        if ($subscriptionVMs.Count -gt 0) {
            # Add VM resource type total for this subscription
            $totalVMDiskSize = ($subscriptionVMs | Measure-Object -Property VMDiskSizeGB -Sum).Sum
            if ($totalVMDiskSize -eq $null) { $totalVMDiskSize = 0 }
            $totalVMDiskSizeTB = [math]::Round($totalVMDiskSize / 1000, 4)
            $totalVMDiskSizeTiB = [math]::Round($totalVMDiskSize / 1024, 4)
            
            $summaryRows += [PSCustomObject]@{
                Subscription = $subscriptionName
                ResourceType = "VM"
                Region = "All"
                Count = $subscriptionVMs.Count
                TotalSizeGB = $totalVMDiskSize
                TotalSizeTB = $totalVMDiskSizeTB
                TotalSizeTiB = $totalVMDiskSizeTiB
            }
            
            # Add regional breakdown for VMs in this subscription
            $vmRegionalBreakdown = $subscriptionVMs | Group-Object Region | ForEach-Object {
                $totalDiskSize = ($_.Group | Measure-Object -Property VMDiskSizeGB -Sum).Sum
                if ($totalDiskSize -eq $null) { $totalDiskSize = 0 }
                $totalDiskSizeTB = [math]::Round($totalDiskSize / 1000, 4)
                $totalDiskSizeTiB = [math]::Round($totalDiskSize / 1024, 4)
                [PSCustomObject]@{
                    Subscription = $subscriptionName
                    ResourceType = "VM"
                    Region = $_.Name
                    Count = $_.Count
                    TotalSizeGB = $totalDiskSize
                    TotalSizeTB = $totalDiskSizeTB
                    TotalSizeTiB = $totalDiskSizeTiB
                }
            } | Sort-Object Region
            
            $summaryRows += $vmRegionalBreakdown
        }
    }
    
    # Process Storage Accounts for this subscription
    if ($Selected.STORAGE) {
        $subscriptionStorage = $StorageAccounts | Where-Object { $_.Subscription -eq $subscriptionName }
        if ($subscriptionStorage.Count -gt 0) {
            # Add Storage resource type total for this subscription
            $totalStorageCapacityBytes = ($subscriptionStorage | Measure-Object -Property UsedCapacityBytes -Sum).Sum
            if ($totalStorageCapacityBytes -eq $null) { $totalStorageCapacityBytes = 0 }
            $totalBlobCount = ($subscriptionStorage | Measure-Object -Property BlobCount -Sum).Sum
            if ($totalBlobCount -eq $null) { $totalBlobCount = 0 }
            $totalStorageCapacityGB = [math]::round(($totalStorageCapacityBytes / 1000000000), 2)
            $totalStorageCapacityTB = [math]::Round($totalStorageCapacityBytes / 1000000000000, 4)
            $totalStorageCapacityTiB = [math]::Round($totalStorageCapacityBytes / 1099511627776, 4)
            
            $summaryRows += [PSCustomObject]@{
                Subscription = $subscriptionName
                ResourceType = "Storage Account (Total Blobs: $totalBlobCount)"
                Region = "All"
                Count = $subscriptionStorage.Count
                TotalSizeGB = $totalStorageCapacityGB
                TotalSizeTB = $totalStorageCapacityTB
                TotalSizeTiB = $totalStorageCapacityTiB
            }
            
            # Add regional breakdown for Storage Accounts in this subscription
            $storageRegionalBreakdown = $subscriptionStorage | Group-Object Region | ForEach-Object {
                $totalCapacityBytes = ($_.Group | Measure-Object -Property UsedCapacityBytes -Sum).Sum
                if ($totalCapacityBytes -eq $null) { $totalCapacityBytes = 0 }
                $totalBlobCount = ($_.Group | Measure-Object -Property BlobCount -Sum).Sum
                if ($totalBlobCount -eq $null) { $totalBlobCount = 0 }
                $totalCapacityGB = [math]::round(($totalCapacityBytes / 1000000000), 2)
                $totalCapacityTB = [math]::Round($totalCapacityBytes / 1000000000000, 4)
                $totalCapacityTiB = [math]::Round($totalCapacityBytes / 1099511627776, 4)
                [PSCustomObject]@{
                    Subscription = $subscriptionName
                    ResourceType = "Storage Account (Total Blobs: $totalBlobCount)"
                    Region = $_.Name
                    Count = $_.Count
                    TotalSizeGB = $totalCapacityGB
                    TotalSizeTB = $totalCapacityTB
                    TotalSizeTiB = $totalCapacityTiB
                }
            } | Sort-Object Region
            
            $summaryRows += $storageRegionalBreakdown
        }
    }
    
    # Process File Shares for this subscription
    if ($Selected.FILESHARE) {
        $subscriptionFileShares = $FileShares | Where-Object { $_.Subscription -eq $subscriptionName }
        if ($subscriptionFileShares.Count -gt 0) {
            # Add File Share resource type total for this subscription
            $totalFileShareCapacityBytes = ($subscriptionFileShares | Measure-Object -Property UsedCapacityBytes -Sum).Sum
            if ($totalFileShareCapacityBytes -eq $null) { $totalFileShareCapacityBytes = 0 }
            $totalFileShareCapacityGB = [math]::round(($totalFileShareCapacityBytes / 1000000000), 2)
            $totalFileShareCapacityTB = [math]::Round($totalFileShareCapacityBytes / 1000000000000, 4)
            $totalFileShareCapacityTiB = [math]::Round($totalFileShareCapacityBytes / 1099511627776, 4)
            
            $summaryRows += [PSCustomObject]@{
                Subscription = $subscriptionName
                ResourceType = "File Share"
                Region = "All"
                Count = $subscriptionFileShares.Count
                TotalSizeGB = $totalFileShareCapacityGB
                TotalSizeTB = $totalFileShareCapacityTB
                TotalSizeTiB = $totalFileShareCapacityTiB
            }
            
            # Add regional breakdown for File Shares in this subscription
            $fileShareRegionalBreakdown = $subscriptionFileShares | Group-Object Region | ForEach-Object {
                $totalCapacityBytes = ($_.Group | Measure-Object -Property UsedCapacityBytes -Sum).Sum
                if ($totalCapacityBytes -eq $null) { $totalCapacityBytes = 0 }
                $totalCapacityGB = [math]::round(($totalCapacityBytes / 1000000000), 2)
                $totalCapacityTB = [math]::Round($totalCapacityBytes / 1000000000000, 4)
                $totalCapacityTiB = [math]::Round($totalCapacityBytes / 1099511627776, 4)
                [PSCustomObject]@{
                    Subscription = $subscriptionName
                    ResourceType = "File Share"
                    Region = $_.Name
                    Count = $_.Count
                    TotalSizeGB = $totalCapacityGB
                    TotalSizeTB = $totalCapacityTB
                    TotalSizeTiB = $totalCapacityTiB
                }
            } | Sort-Object Region
            
            $summaryRows += $fileShareRegionalBreakdown
        }
    }
    
    # Process NetApp Files for this subscription
    if ($Selected.NETAPP) {
        $subscriptionNetAppVolumes = $NetAppVolumes | Where-Object { $_.Subscription -eq $subscriptionName }
        if ($subscriptionNetAppVolumes.Count -gt 0) {
            # Add NetApp Files resource type total for this subscription
            $totalNetAppCapacityBytes = ($subscriptionNetAppVolumes | Measure-Object -Property UsedCapacityBytes -Sum).Sum
            if ($totalNetAppCapacityBytes -eq $null) { $totalNetAppCapacityBytes = 0 }
            $totalNetAppCapacityGB = [math]::round(($totalNetAppCapacityBytes / 1000000000), 2)
            $totalNetAppCapacityTB = [math]::Round($totalNetAppCapacityBytes / 1000000000000, 4)
            $totalNetAppCapacityTiB = [math]::Round($totalNetAppCapacityBytes / 1099511627776, 4)
            
            $summaryRows += [PSCustomObject]@{
                Subscription = $subscriptionName
                ResourceType = "NetApp Files Volume"
                Region = "All"
                Count = $subscriptionNetAppVolumes.Count
                TotalSizeGB = $totalNetAppCapacityGB
                TotalSizeTB = $totalNetAppCapacityTB
                TotalSizeTiB = $totalNetAppCapacityTiB
            }
            
            # Add regional breakdown for NetApp Files in this subscription
            $netAppRegionalBreakdown = $subscriptionNetAppVolumes | Group-Object Region | ForEach-Object {
                $totalCapacityBytes = ($_.Group | Measure-Object -Property UsedCapacityBytes -Sum).Sum
                if ($totalCapacityBytes -eq $null) { $totalCapacityBytes = 0 }
                $totalCapacityGB = [math]::round(($totalCapacityBytes / 1000000000), 2)
                $totalCapacityTB = [math]::Round($totalCapacityBytes / 1000000000000, 4)
                $totalCapacityTiB = [math]::Round($totalCapacityBytes / 1099511627776, 4)
                [PSCustomObject]@{
                    Subscription = $subscriptionName
                    ResourceType = "NetApp Files Volume"
                    Region = $_.Name
                    Count = $_.Count
                    TotalSizeGB = $totalCapacityGB
                    TotalSizeTB = $totalCapacityTB
                    TotalSizeTiB = $totalCapacityTiB
                }
            } | Sort-Object Region
            
            $summaryRows += $netAppRegionalBreakdown
        }
    }
    
    # Process SQL for this subscription
    if ($Selected.SQL) {
        # SQL Managed Instances per-subscription summary
        $subscriptionSqlMI = $SqlInstancesInventory | Where-Object { $_.Subscription -eq $subscriptionName }
        if ($subscriptionSqlMI.Count -gt 0) {
            # Add SQL Managed Instances resource type total for this subscription
            $totalMIStorageUsed = ($subscriptionSqlMI | Measure-Object -Property StorageUsedGB -Sum).Sum
            if ($totalMIStorageUsed -eq $null) { $totalMIStorageUsed = 0 }
            $totalMIStorageTB = [math]::Round($totalMIStorageUsed / 1000, 4)
            $totalMIStorageTiB = [math]::Round($totalMIStorageUsed / 1024, 4)
            
            $summaryRows += [PSCustomObject]@{
                Subscription = $subscriptionName
                ResourceType = "SQL Managed Instances"
                Region = "All"
                Count = $subscriptionSqlMI.Count
                TotalSizeGB = [math]::Round($totalMIStorageUsed, 2)
                TotalSizeTB = $totalMIStorageTB
                TotalSizeTiB = $totalMIStorageTiB
            }
            
            # Add regional breakdown for SQL Managed Instances in this subscription
            $sqlMIRegionalBreakdown = $subscriptionSqlMI | Group-Object Region | ForEach-Object {
                $totalStorageUsed = ($_.Group | Measure-Object -Property StorageUsedGB -Sum).Sum
                if ($totalStorageUsed -eq $null) { $totalStorageUsed = 0 }
                $totalStorageTB = [math]::Round($totalStorageUsed / 1000, 4)
                $totalStorageTiB = [math]::Round($totalStorageUsed / 1024, 4)
                [PSCustomObject]@{
                    Subscription = $subscriptionName
                    ResourceType = "SQL Managed Instances"
                    Region = $_.Name
                    Count = $_.Count
                    TotalSizeGB = [math]::Round($totalStorageUsed, 2)
                    TotalSizeTB = $totalStorageTB
                    TotalSizeTiB = $totalStorageTiB
                }
            } | Sort-Object Region
            
            $summaryRows += $sqlMIRegionalBreakdown
        }
        
        # SQL Databases per-subscription summary
        $subscriptionSqlDB = $SqlDbInventory | Where-Object { $_.Subscription -eq $subscriptionName }
        if ($subscriptionSqlDB.Count -gt 0) {
            # Add SQL Databases resource type total for this subscription
            $totalDBMaxSize = ($subscriptionSqlDB | Measure-Object -Property MaxSizeGB -Sum).Sum
            if ($totalDBMaxSize -eq $null) { $totalDBMaxSize = 0 }
            $totalDBSizeTB = [math]::Round($totalDBMaxSize / 1000, 4)
            $totalDBSizeTiB = [math]::Round($totalDBMaxSize / 1024, 4)
            
            $summaryRows += [PSCustomObject]@{
                Subscription = $subscriptionName
                ResourceType = "SQL Databases"
                Region = "All"
                Count = $subscriptionSqlDB.Count
                TotalSizeGB = [math]::Round($totalDBMaxSize, 2)
                TotalSizeTB = $totalDBSizeTB
                TotalSizeTiB = $totalDBSizeTiB
            }
            
            # Add regional breakdown for SQL Databases in this subscription
            $sqlDBRegionalBreakdown = $subscriptionSqlDB | Group-Object Region | ForEach-Object {
                $totalMaxSize = ($_.Group | Measure-Object -Property MaxSizeGB -Sum).Sum
                if ($totalMaxSize -eq $null) { $totalMaxSize = 0 }
                $totalSizeTB = [math]::Round($totalMaxSize / 1000, 4)
                $totalSizeTiB = [math]::Round($totalMaxSize / 1024, 4)
                [PSCustomObject]@{
                    Subscription = $subscriptionName
                    ResourceType = "SQL Databases"
                    Region = $_.Name
                    Count = $_.Count
                    TotalSizeGB = [math]::Round($totalMaxSize, 2)
                    TotalSizeTB = $totalSizeTB
                    TotalSizeTiB = $totalSizeTiB
                }
            } | Sort-Object Region
            
            $summaryRows += $sqlDBRegionalBreakdown
        }
    }
    
    # CosmosDB per-subscription summary
    if ($Selected.COSMOS -and $CosmosDBs.Count -gt 0) {
        $subscriptionCosmosDBs = $CosmosDBs | Where-Object { $_.Subscription -eq $subscriptionName }
        
        if ($subscriptionCosmosDBs.Count -gt 0) {
            # Calculate totals
            $totalDataUsage = 0
            foreach ($cosmos in $subscriptionCosmosDBs) {
                if ($cosmos.DataUsage -ne $null -and $cosmos.DataUsage -ne '') {
                    $totalDataUsage += [double]$cosmos.DataUsage
                }
            }
            $totalStorageGB = if ($totalDataUsage -gt 0) { [math]::Round($totalDataUsage / 1000000000, 4) } else { 0 }
            $totalStorageTB = if ($totalDataUsage -gt 0) { [math]::Round($totalDataUsage / 1000000000000, 4) } else { 0 }
            $totalStorageTiB = if ($totalDataUsage -gt 0) { [math]::Round($totalDataUsage / 1099511627776, 4) } else { 0 }
            
            $summaryRows += [PSCustomObject]@{
                Subscription = $subscriptionName
                ResourceType = "CosmosDB"
                Region = "All"
                Count = $subscriptionCosmosDBs.Count
                TotalSizeGB = $totalStorageGB
                TotalSizeTB = $totalStorageTB
                TotalSizeTiB = $totalStorageTiB
            }
            
            # Add regional breakdown for CosmosDB in this subscription
            $cosmosRegionalBreakdown = $subscriptionCosmosDBs | Group-Object Location | ForEach-Object {
                $totalDataUsage = 0
                foreach ($cosmos in $_.Group) {
                    if ($cosmos.DataUsage -ne $null -and $cosmos.DataUsage -ne '') {
                        $totalDataUsage += [double]$cosmos.DataUsage
                    }
                }
                $totalStorageGB = if ($totalDataUsage -gt 0) { [math]::Round($totalDataUsage / 1000000000, 4) } else { 0 }
                $totalStorageTB = if ($totalDataUsage -gt 0) { [math]::Round($totalDataUsage / 1000000000000, 4) } else { 0 }
                $totalStorageTiB = if ($totalDataUsage -gt 0) { [math]::Round($totalDataUsage / 1099511627776, 4) } else { 0 }
                [PSCustomObject]@{
                    Subscription = $subscriptionName
                    ResourceType = "CosmosDB"
                    Region = $_.Name
                    Count = $_.Count
                    TotalSizeGB = $totalStorageGB
                    TotalSizeTB = $totalStorageTB
                    TotalSizeTiB = $totalStorageTiB
                }
            } | Sort-Object Region
            
            $summaryRows += $cosmosRegionalBreakdown
        }
    }
    
    # MySQL per-subscription summary
    if ($Selected.SQL -and $MySQLServers.Count -gt 0) {
        $subscriptionMySQLServers = $MySQLServers | Where-Object { $_.Subscription -eq $subscriptionName }
        
        if ($subscriptionMySQLServers.Count -gt 0) {
            # Calculate totals
            $totalStorageUsedGB = 0
            foreach ($mysql in $subscriptionMySQLServers) {
                if ($mysql.StorageUsedGB -ne $null -and $mysql.StorageUsedGB -ne '') {
                    $totalStorageUsedGB += [double]$mysql.StorageUsedGB
                }
            }
            $totalStorageTB = if ($totalStorageUsedGB -gt 0) { [math]::Round($totalStorageUsedGB / 1000, 4) } else { 0 }
            $totalStorageTiB = if ($totalStorageUsedGB -gt 0) { [math]::Round($totalStorageUsedGB / 1024, 4) } else { 0 }
            
            $summaryRows += [PSCustomObject]@{
                Subscription = $subscriptionName
                ResourceType = "MySQL Servers"
                Region = "All"
                Count = $subscriptionMySQLServers.Count
                TotalSizeGB = [math]::Round($totalStorageUsedGB, 4)
                TotalSizeTB = $totalStorageTB
                TotalSizeTiB = $totalStorageTiB
            }
            
            # Add regional breakdown for MySQL in this subscription
            $mysqlRegionalBreakdown = $subscriptionMySQLServers | Group-Object Location | ForEach-Object {
                $totalStorageUsedGB = 0
                foreach ($mysql in $_.Group) {
                    if ($mysql.StorageUsedGB -ne $null -and $mysql.StorageUsedGB -ne '') {
                        $totalStorageUsedGB += [double]$mysql.StorageUsedGB
                    }
                }
                $totalStorageTB = if ($totalStorageUsedGB -gt 0) { [math]::Round($totalStorageUsedGB / 1000, 4) } else { 0 }
                $totalStorageTiB = if ($totalStorageUsedGB -gt 0) { [math]::Round($totalStorageUsedGB / 1024, 4) } else { 0 }
                [PSCustomObject]@{
                    Subscription = $subscriptionName
                    ResourceType = "MySQL Servers"
                    Region = $_.Name
                    Count = $_.Count
                    TotalSizeGB = [math]::Round($totalStorageUsedGB, 4)
                    TotalSizeTB = $totalStorageTB
                    TotalSizeTiB = $totalStorageTiB
                }
            } | Sort-Object Region
            
            $summaryRows += $mysqlRegionalBreakdown
        }
    }
    
    # PostgreSQL per-subscription summary
    if ($Selected.SQL -and $PostgreSQLServers.Count -gt 0) {
        $subscriptionPostgreSQLServers = $PostgreSQLServers | Where-Object { $_.Subscription -eq $subscriptionName }
        
        if ($subscriptionPostgreSQLServers.Count -gt 0) {
            # Calculate totals
            $totalStorageUsedGB = 0
            foreach ($postgres in $subscriptionPostgreSQLServers) {
                if ($postgres.StorageUsedGB -ne $null -and $postgres.StorageUsedGB -ne '') {
                    $totalStorageUsedGB += [double]$postgres.StorageUsedGB
                }
            }
            $totalStorageTB = if ($totalStorageUsedGB -gt 0) { [math]::Round($totalStorageUsedGB / 1000, 4) } else { 0 }
            $totalStorageTiB = if ($totalStorageUsedGB -gt 0) { [math]::Round($totalStorageUsedGB / 1024, 4) } else { 0 }
            
            $summaryRows += [PSCustomObject]@{
                Subscription = $subscriptionName
                ResourceType = "PostgreSQL Servers"
                Region = "All"
                Count = $subscriptionPostgreSQLServers.Count
                TotalSizeGB = [math]::Round($totalStorageUsedGB, 4)
                TotalSizeTB = $totalStorageTB
                TotalSizeTiB = $totalStorageTiB
            }
            
            # Add regional breakdown for PostgreSQL in this subscription
            $postgresRegionalBreakdown = $subscriptionPostgreSQLServers | Group-Object Location | ForEach-Object {
                $totalStorageUsedGB = 0
                foreach ($postgres in $_.Group) {
                    if ($postgres.StorageUsedGB -ne $null -and $postgres.StorageUsedGB -ne '') {
                        $totalStorageUsedGB += [double]$postgres.StorageUsedGB
                    }
                }
                $totalStorageTB = if ($totalStorageUsedGB -gt 0) { [math]::Round($totalStorageUsedGB / 1000, 4) } else { 0 }
                $totalStorageTiB = if ($totalStorageUsedGB -gt 0) { [math]::Round($totalStorageUsedGB / 1024, 4) } else { 0 }
                [PSCustomObject]@{
                    Subscription = $subscriptionName
                    ResourceType = "PostgreSQL Servers"
                    Region = $_.Name
                    Count = $_.Count
                    TotalSizeGB = [math]::Round($totalStorageUsedGB, 4)
                    TotalSizeTB = $totalStorageTB
                    TotalSizeTiB = $totalStorageTiB
                }
            } | Sort-Object Region
            
            $summaryRows += $postgresRegionalBreakdown
        }
    }
    
    # AKS per-subscription summary
    if ($Selected.AKS -and $AKSClusters.Count -gt 0) {
        $subscriptionAKSClusters = $AKSClusters | Where-Object { $_.Subscription -eq $subscriptionName }
        
        if ($subscriptionAKSClusters.Count -gt 0) {
            # Calculate totals
            $totalPVStorageGB = 0
            $totalPVs = 0
            $totalPVCs = 0
            foreach ($aks in $subscriptionAKSClusters) {
                if ($aks.PersistentVolumeCapacityGB -and $aks.PersistentVolumeCapacityGB -ne '' -and $null -ne $aks.PersistentVolumeCapacityGB) {
                    $totalPVStorageGB += [double]$aks.PersistentVolumeCapacityGB
                }
                if ($aks.PersistentVolumeCount -and $aks.PersistentVolumeCount -ne '' -and $null -ne $aks.PersistentVolumeCount) {
                    $totalPVs += [int]$aks.PersistentVolumeCount
                }
                if ($aks.PersistentVolumeClaimCount -and $aks.PersistentVolumeClaimCount -ne '' -and $null -ne $aks.PersistentVolumeClaimCount) {
                    $totalPVCs += [int]$aks.PersistentVolumeClaimCount
                }
            }
            $totalStorageTB = if ($totalPVStorageGB -gt 0) { [math]::Round($totalPVStorageGB / 1000, 4) } else { 0 }
            $totalStorageTiB = if ($totalPVStorageGB -gt 0) { [math]::Round($totalPVStorageGB / 1024, 4) } else { 0 }
            
            $summaryRows += [PSCustomObject]@{
                Subscription = $subscriptionName
                ResourceType = "AKS Clusters (PVs: $totalPVs, PVCs: $totalPVCs)"
                Region = "All"
                Count = $subscriptionAKSClusters.Count
                TotalSizeGB = [math]::Round($totalPVStorageGB, 4)
                TotalSizeTB = $totalStorageTB
                TotalSizeTiB = $totalStorageTiB
            }
            
            # Add regional breakdown for AKS in this subscription
            $aksRegionalBreakdown = $subscriptionAKSClusters | Group-Object Region | ForEach-Object {
                $totalPVStorageGB = 0
                $totalPVs = 0
                $totalPVCs = 0
                foreach ($aks in $_.Group) {
                    if ($aks.PersistentVolumeCapacityGB -and $aks.PersistentVolumeCapacityGB -ne '' -and $null -ne $aks.PersistentVolumeCapacityGB) {
                        $totalPVStorageGB += [double]$aks.PersistentVolumeCapacityGB
                    }
                    if ($aks.PersistentVolumeCount -and $aks.PersistentVolumeCount -ne '' -and $null -ne $aks.PersistentVolumeCount) {
                        $totalPVs += [int]$aks.PersistentVolumeCount
                    }
                    if ($aks.PersistentVolumeClaimCount -and $aks.PersistentVolumeClaimCount -ne '' -and $null -ne $aks.PersistentVolumeClaimCount) {
                        $totalPVCs += [int]$aks.PersistentVolumeClaimCount
                    }
                }
                $totalStorageTB = if ($totalPVStorageGB -gt 0) { [math]::Round($totalPVStorageGB / 1000, 4) } else { 0 }
                $totalStorageTiB = if ($totalPVStorageGB -gt 0) { [math]::Round($totalPVStorageGB / 1024, 4) } else { 0 }
                [PSCustomObject]@{
                    Subscription = $subscriptionName
                    ResourceType = "AKS Clusters (PVs: $totalPVs, PVCs: $totalPVCs)"
                    Region = $_.Name
                    Count = $_.Count
                    TotalSizeGB = [math]::Round($totalPVStorageGB, 4)
                    TotalSizeTB = $totalStorageTB
                    TotalSizeTiB = $totalStorageTiB
                }
            } | Sort-Object Region
            
            $summaryRows += $aksRegionalBreakdown
        }
    }

    if ($Selected.CLOUDCONFIG) {
        $subscriptionCloudConfigResources = @(
            $CloudConfigResources |
                Where-Object { $_.Subscription -eq $subscriptionName }
        )
        if ($subscriptionCloudConfigResources.Count -gt 0) {
            $cloudConfigTypeBreakdown = $subscriptionCloudConfigResources |
                Group-Object ResourceType |
                ForEach-Object {
                    [PSCustomObject]@{
                        Subscription = $subscriptionName
                        ResourceType = "CloudConfig: $($_.Name)"
                        Region = "All"
                        Count = $_.Count
                        TotalSizeGB = ""
                        TotalSizeTB = ""
                        TotalSizeTiB = ""
                    }
                } |
                Sort-Object ResourceType
            $summaryRows += $cloudConfigTypeBreakdown

            $cloudConfigRegionalBreakdown = $subscriptionCloudConfigResources |
                Group-Object ResourceType, Region |
                ForEach-Object {
                    $first = $_.Group[0]
                    [PSCustomObject]@{
                        Subscription = $subscriptionName
                        ResourceType = "CloudConfig: $($first.ResourceType)"
                        Region = $first.Region
                        Count = $_.Count
                        TotalSizeGB = ""
                        TotalSizeTB = ""
                        TotalSizeTiB = ""
                    }
                } |
                Sort-Object ResourceType, Region
            $summaryRows += $cloudConfigRegionalBreakdown
        }
    }
    
    # Add gap after each subscription
    $summaryRows += [PSCustomObject]@{ 
        Subscription = ""
        ResourceType = ""
        Region = ""
        Count = ""
        TotalSizeGB = ""
        TotalSizeTB = ""
        TotalSizeTiB = ""
    }
}


# Export summary if we have any rows
if ($summaryRows.Count) {  
    Write-Progress -Id 5 -Activity "Generating Output Files" -Status "Writing comprehensive summary..." -PercentComplete 75
    $summaryRows | Export-Csv (Join-Path $outdir "azure_inventory_summary_$dateStr.csv") -NoTypeInformation  
    Write-Host "azure_inventory_summary_$dateStr.csv file has been written to $outdir" -ForegroundColor Cyan
}  

Write-Host "`n=== All Output Files Created Successfully ===" -ForegroundColor Green

Write-Progress -Id 5 -Activity "Generating Output Files" -Status "Creating ZIP archive..." -PercentComplete 90

Stop-Transcript

# Zip results  
$zipfile = Join-Path $PWD ("azure_sizing_" + $dateStr + ".zip")  
Add-Type -AssemblyName System.IO.Compression.FileSystem  
[IO.Compression.ZipFile]::CreateFromDirectory($outdir, $zipfile)  

# Complete all progress indicators
Write-Progress -Id 5 -Activity "Generating Output Files" -Completed

# Clean up - delete the output directory after ZIP creation
Write-Host "Cleaning up temporary files..." -ForegroundColor Yellow
Remove-Item -Path $outdir -Recurse -Force
Write-Host "Temporary directory removed: $outdir" -ForegroundColor Green
  
# Show final results on console
Write-Host "`nInventory complete. Results in $zipfile`n" -ForegroundColor Green
Write-Host "All output files have been compressed into the ZIP archive. Please provide to Commvault representative." -ForegroundColor Cyan