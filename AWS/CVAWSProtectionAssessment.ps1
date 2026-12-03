<#
.SYNOPSIS
    Data protection assessment module for CVAWSCloudSizingScript.ps1.

.DESCRIPTION
    This module is loaded automatically by CVAWSCloudSizingScript.ps1 when it is present in the same
    folder. It is not run on its own. When it is not present, the sizing script runs as a pure
    inventory tool.

    A sizing inventory answers "how much data is there". This module answers the questions that
    follow:
      - Is this data backed up at all?
      - What is protecting it: AWS Backup, Data Lifecycle Manager, RDS automated backups and
        point-in-time recovery, S3 versioning, Object Lock or replication, a third-party backup
        product, or automation that could not be identified?
      - How recent is the most recent recovery point, and how long is it retained?
      - What is wrong with the protection that exists, and how is it corrected?
      - What could not be determined, and why?

    Assessed services: EC2 and attached EBS volumes, unattached EBS volumes, RDS and Aurora, and S3.
    Every other inventoried service is reported as NotAssessed with a stated reason, so no resource
    is presented as safe without evidence.

    Reporting principles:
      - Absence of evidence is never reported as absence of protection. When a required source
        cannot be read, the resource is reported as NotAssessed and the cause is recorded.
      - AWS does not record which product created a snapshot. Backup tool identity is therefore
        inferred from tags, resource identifiers, descriptions and snapshot cadence, and every
        inferred attribution is marked as such with the evidence behind it.
      - Resource sizes and all existing inventory output are read, never modified. The one
        deliberate difference is Aurora: cluster members share one storage volume, so this module
        counts that storage once per cluster in its own totals.

.NOTES
    Added to the run when this module is loaded:
      - Worksheets: Protection Summary, Risk Findings, Rule Reference, How To Read
      - Protection columns on the EC2, S3, RDS and Unattached Volume detail sheets
      - aws_protection_report_<timestamp>.json, unless -OutputFormat Excel is specified
      - A protection and risk summary printed at the end of the run

    Optional modules: AWS.Tools.Backup and AWS.Tools.DLM. Without AWS.Tools.Backup, AWS Backup
    coverage cannot be ruled out, so resources with no other evidence are reported as NotAssessed
    rather than Unprotected.

    Processing sequence for each inventoried resource:
      1. The sizing script builds the inventory object and calls Add-ResourceProtection.
      2. Evidence for the account and region is collected once and cached for reuse
         (AWS Backup, DLM, EBS snapshots, RDS snapshots and clusters).
      3. The resource is matched against that evidence to determine what protects it.
      4. Rules are evaluated to produce findings with severity and remediation.
      5. A protection status is derived and protection columns are attached to the inventory object.
#>

$script:ProtScriptVersion = '1.1.0'
$script:ProtectionReady = $false
$script:ProtectionColumns = @('ProtectionStatus','ProtectedBy','DetectedTools','LastBackupTimeUtc','BackupAgeHours','RetentionDays','FindingCount','HighestSeverity','TopFinding')
$script:ConfidenceRank = @{ High = 3; Medium = 2; Low = 1 }
$script:SeverityRank = @{ Critical = 4; High = 3; Medium = 2; Low = 1; Info = 0 }
$script:ProtAssessedServices = @('EC2','UnattachedVolumes','RDS','S3')

# ---------------------------------------------------------------------------
# Backup tool signatures
#
# AWS does not record which product created a snapshot, so tool identity is always inferred.
# Signals are ranked by reliability: a marker written by an AWS service is fact; a product name in
# a tag key is strong evidence; the same name in free text is weaker; and a regular snapshot
# cadence proves automation is running without naming the product behind it.
# ---------------------------------------------------------------------------
$script:BuiltInToolSignatures = @(
    @{ Tool = 'Commvault';            Pattern = 'commvault|cvlt|cvbackup|simpana' },
    @{ Tool = 'Veeam';                Pattern = 'veeam' },
    @{ Tool = 'Rubrik';               Pattern = 'rubrik' },
    @{ Tool = 'Cohesity';             Pattern = 'cohesity' },
    @{ Tool = 'N2WS';                 Pattern = 'n2ws|cpm-backup|cpmdata' },
    @{ Tool = 'Druva';                Pattern = 'druva|phoenix-backup' },
    @{ Tool = 'Veritas NetBackup';    Pattern = 'veritas|netbackup|nbu' },
    @{ Tool = 'Clumio';               Pattern = 'clumio' },
    @{ Tool = 'CloudCasa';            Pattern = 'cloudcasa' },
    @{ Tool = 'HYCU';                 Pattern = 'hycu' },
    @{ Tool = 'Dell PowerProtect';    Pattern = 'powerprotect|avamar|networker' },
    @{ Tool = 'Acronis';              Pattern = 'acronis' },
    @{ Tool = 'MSP360';               Pattern = 'msp360|cloudberry' },
    @{ Tool = 'Zerto';                Pattern = 'zerto' },
    @{ Tool = 'Velero';               Pattern = 'velero' },
    @{ Tool = 'Kasten K10';           Pattern = 'kasten|k10' },
    @{ Tool = 'Trilio';               Pattern = 'trilio' },
    @{ Tool = 'Unitrends';            Pattern = 'unitrends' },
    @{ Tool = 'Arcserve';             Pattern = 'arcserve' },
    @{ Tool = 'Storage Guardian';     Pattern = 'storageguardian' }
)

# Tag namespaces that indicate organizational ownership or AWS management rather than a backup product.
$script:NonToolNamespaces = @(
    'aws','amazon','kubernetes.io','k8s.io','ebs.csi.aws.com','efs.csi.aws.com','eks','ecs','elasticbeanstalk',
    'cloudformation','terraform','pulumi','ansible','chef','puppet','user','env','environment','owner','team',
    'cost','costcenter','cost-center','project','app','application','department','dept','business','businessunit',
    'tier','role','name','service','product','customer','client','region','compliance','security','data','map-migrated',
    'contact','email','created','createdby','managedby','stack','version','release','purpose','status','lifecycle'
)

# Tag keys implying policy-driven protection even when no vendor name appears.
$script:BackupIntentKeyPattern = '(?<![a-z0-9])(backup|bkup|bkp|snapshotpolicy|snapshot-policy|snapschedule|retention|protectiongroup|protection-policy|rpo|rto)(?![a-z0-9])'

# ---------------------------------------------------------------------------
# Rule catalog
# Every finding the assessment can raise is registered here with its default severity, the business
# reason it matters, and the remediation reported to the customer.
# ---------------------------------------------------------------------------
$script:RuleCatalog = [ordered]@{}
function Register-ProtectionRule {
    param([string]$Id, [string]$Severity, [string]$Service, [string]$Title, [string]$Why, [string]$Fix)
    $script:RuleCatalog[$Id] = [ordered]@{
        ruleId = $Id; defaultSeverity = $Severity; service = $Service
        title = $Title; whyItMatters = $Why; remediation = $Fix
    }
}

Register-ProtectionRule 'AWS-EBS-001' 'High' 'EC2/EBS' 'No backup or snapshot detected for the volume(s)' 'Data on these EBS volumes cannot be restored if the volume or instance is lost, corrupted or deleted.' 'Protect with an AWS Backup plan, a DLM policy, or another backup tool, then verify a first recovery point exists.'
Register-ProtectionRule 'AWS-EBS-002' 'High' 'EC2/EBS' 'Some attached volumes have no backup or snapshot' 'The instance is only partially recoverable; the unprotected volumes hold data that would be lost.' 'Add the unprotected volumes to the backup plan or DLM policy (check tag-based selections).'
Register-ProtectionRule 'AWS-EBS-003' 'High' 'EC2/EBS' 'Latest backup is older than the stale threshold' 'Backups have effectively stopped; recovery would lose more data than the stale threshold allows.' 'Check the backup job or policy that should be producing recovery points and fix the failure.'
Register-ProtectionRule 'AWS-EBS-004' 'Medium' 'EC2/EBS' 'Latest backup is older than the freshness threshold' 'The recovery point is older than expected for a daily backup.' 'Confirm the schedule matches the required RPO.'
Register-ProtectionRule 'AWS-EBS-005' 'Medium' 'EC2/EBS' 'Snapshots appear ad-hoc (no policy-driven protection detected)' 'Ad-hoc snapshots depend on people remembering; there is no evidence of scheduled, retention-managed protection.' 'Move to AWS Backup, DLM or another policy-driven backup tool.'
Register-ProtectionRule 'AWS-EBS-006' 'Low' 'EC2/EBS' 'Unencrypted EBS volume(s)' 'Snapshots of unencrypted volumes are unencrypted and cannot be shared or copied as securely.' 'Enable encryption (snapshot copy with encryption, or default EBS encryption).'
Register-ProtectionRule 'AWS-RDS-001' 'High' 'RDS' 'Automated backups (and point-in-time recovery) are disabled' 'With retention 0 there are no automated backups and no PITR for this database.' 'Set BackupRetentionPeriod to at least the minimum retention; consider AWS Backup for longer retention.'
Register-ProtectionRule 'AWS-RDS-002' 'Medium' 'RDS' 'Backup retention is shorter than the minimum retention threshold' 'Short retention limits how far back the database can be restored.' 'Increase BackupRetentionPeriod or use AWS Backup with longer retention.'
Register-ProtectionRule 'AWS-RDS-003' 'Medium' 'RDS' 'Deletion protection is disabled' 'Automated backups are deleted with the instance, so an accidental delete can destroy the data and its backups together.' 'Enable deletion protection and ensure final snapshots or AWS Backup recovery points exist.'
Register-ProtectionRule 'AWS-RDS-004' 'Medium' 'RDS' 'Latest recovery point is older than expected' 'Point-in-time recovery or snapshots are not advancing as expected.' 'Check instance status, backup window and any backup job failures.'
Register-ProtectionRule 'AWS-RDS-005' 'Low' 'RDS' 'Storage is not encrypted' 'Unencrypted storage means backups and snapshots are unencrypted.' 'Create an encrypted copy via snapshot and migrate.'
Register-ProtectionRule 'AWS-RDS-006' 'Medium' 'RDS' 'Instance is in a state that can block backups' 'Instances in failed, storage-full or incompatible states may not produce backups.' 'Resolve the instance state, then verify backups resume.'
Register-ProtectionRule 'AWS-S3-001' 'High' 'S3' 'No versioning, Object Lock, replication or AWS Backup protection' 'Deleted or overwritten objects cannot be recovered.' 'Enable versioning (plus Object Lock for immutability) and/or protect the bucket with AWS Backup or replication.'
Register-ProtectionRule 'AWS-S3-002' 'Medium' 'S3' 'Versioning is suspended' 'New overwrites and deletes are not versioned, so earlier protection is eroding.' 'Re-enable versioning.'
Register-ProtectionRule 'AWS-S3-003' 'Low' 'S3' 'Versioning is the only protection and there is no immutability' 'Anyone with delete permissions can permanently remove object versions - no Object Lock, no separate backup copy.' 'Add Object Lock, replication to another account, or AWS Backup with a locked vault.'
Register-ProtectionRule 'AWS-S3-004' 'Medium' 'S3' 'Lifecycle rule expires noncurrent versions quickly' 'The recovery window for deleted or overwritten objects is shorter than the minimum retention threshold.' 'Lengthen NoncurrentVersionExpiration or document the accepted recovery window.'
Register-ProtectionRule 'AWS-S3-005' 'Medium' 'S3' 'Replication rules are disabled' 'Replication is configured but not running, so the replica is not being kept current.' 'Enable the replication rule or remove the stale configuration.'
Register-ProtectionRule 'AWS-S3-006' 'Low' 'S3' 'Bucket-level Block Public Access is not fully enabled' 'Data may be exposed publicly. Account-level settings are not evaluated by this script.' 'Enable all four Block Public Access settings unless public access is intended.'
Register-ProtectionRule 'AWS-S3-007' 'Low' 'S3' 'Default bucket encryption is not configured' 'Objects written without explicit encryption headers are stored unencrypted, and any backup copies inherit that.' 'Enable default encryption (SSE-S3 or SSE-KMS) on the bucket.'
Register-ProtectionRule 'AWS-RDS-007' 'Medium' 'RDS' 'Automated backups are not replicated to another region' 'Backups exist only in the source region, so a regional outage can take the database and its backups together.' 'Enable cross-region automated backup replication, or add an AWS Backup copy action to a vault in another region.'
Register-ProtectionRule 'AWS-BKP-001' 'Medium' 'AWSBackup' 'Backup vault has recovery points but no Vault Lock' 'Without Vault Lock, backups can be deleted by a compromised or malicious principal - the primary ransomware risk.' 'Enable AWS Backup Vault Lock (governance or compliance mode).'
Register-ProtectionRule 'AWS-BKP-002' 'Medium' 'AWSBackup' 'Backup plan rule has no cross-region or cross-account copy' 'All backups stay in one account and region, so a regional outage or account compromise can take the data and its backups together.' 'Add a copy action to a vault in another region or account.'
Register-ProtectionRule 'AWS-BKP-003' 'High' 'AWSBackup' 'Latest AWS Backup job for the resource failed, expired or aborted' 'The most recent attempt to protect this resource did not succeed.' 'Review the job status message and fix permissions, vault or resource issues.'
Register-ProtectionRule 'AWS-BKP-004' 'High' 'AWSBackup' 'AWS Backup jobs failed in the last 30 days in this region' 'Failed jobs mean gaps in protection.' 'Review failed jobs and their status messages.'
Register-ProtectionRule 'AWS-BKP-005' 'Medium' 'AWSBackup' 'Resource types are not opted in to AWS Backup in this region' 'Plans that select these resource types will silently not protect them.' 'Opt the resource types in under AWS Backup settings for this region.'
Register-ProtectionRule 'AWS-BKP-006' 'Low' 'AWSBackup' 'Intermittent AWS Backup job problems in the last 30 days' 'Some jobs for this resource failed, but a later job succeeded.' 'Review the failure messages to prevent recurrence.'
Register-ProtectionRule 'AWS-DLM-001' 'Medium' 'DLM' 'Data Lifecycle Manager policy is not enabled' 'A disabled or errored DLM policy creates no snapshots.' 'Enable the policy or fix the reported error.'

# ---------------------------------------------------------------------------
# Helper functions
# ---------------------------------------------------------------------------
function Format-ProtIso {
    param($Time)
    if ($null -eq $Time) { return $null }
    try { return ([datetime]$Time).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ') } catch { return [string]$Time }
}

function Get-ProtUtcProp {
    param($Obj, [string]$Name)
    if ($null -eq $Obj) { return $null }
    $utcProp = $Obj.PSObject.Properties["${Name}Utc"]
    $v = if ($utcProp -and $null -ne $utcProp.Value) { $utcProp.Value } else { $Obj.$Name }
    if ($v -is [datetime]) { return $v.ToUniversalTime() }
    return $null
}

function Get-ProtAgeHours {
    param($Time)
    if ($null -eq $Time) { return $null }
    return [math]::Round(((Get-Date).ToUniversalTime() - ([datetime]$Time).ToUniversalTime()).TotalHours, 1)
}

function Get-ProtLaterTime {
    param($A, $B)
    if ($null -eq $A) { return $B }
    if ($null -eq $B) { return $A }
    if ($A -gt $B) { return $A }
    return $B
}

function Get-ProtInner {
    param($Obj, [string]$Name)
    if ($null -ne $Obj -and $Obj.PSObject.Properties[$Name]) { return $Obj.$Name }
    return $Obj
}

function Get-ProtArnPartition {
    if ($script:Config -and $script:Config.Partition -eq 'GovCloud') { return 'aws-us-gov' }
    return 'aws'
}

function Get-ProtAwsErrorCode {
    param($ErrorRecord)
    $ex = $ErrorRecord.Exception
    $code = $null
    if ($ex -and $ex.PSObject.Properties['ErrorCode']) { $code = $ex.ErrorCode }
    if (-not $code -and $ex -and $ex.InnerException -and $ex.InnerException.PSObject.Properties['ErrorCode']) { $code = $ex.InnerException.ErrorCode }
    if (-not $code -and $ex) { $code = $ex.GetType().Name }
    return [string]$code
}

function ConvertTo-ProtTagMap {
    param($TagCollection)
    $map = @{}
    foreach ($t in @($TagCollection)) {
        if ($t -and $t.Key) { $map[[string]$t.Key] = [string]$t.Value }
    }
    return $map
}

function Add-ProtCollectionGap {
    param([string]$AccountId, [string]$Region, [string]$Service, [string]$Api, [string]$ErrorCode, [string]$Message, [string]$Impact)
    $key = "$AccountId|$Region|$Service|$Api|$ErrorCode"
    if ($script:CollectionGapIndex.ContainsKey($key)) {
        $script:CollectionGapIndex[$key].occurrences++
        return
    }
    $gap = [ordered]@{
        accountId = $AccountId; region = $Region; service = $Service; api = $Api
        errorCode = $ErrorCode; message = $Message; impact = $Impact; occurrences = 1
    }
    $script:CollectionGapIndex[$key] = $gap
    [void]$script:CollectionGaps.Add($gap)
}

function Invoke-ProtectionProbe {
    param([scriptblock]$Call, [string]$AccountId, [string]$Region, [string]$Service, [string]$Api, [string]$Impact)
    try {
        return @{ State = 'Ok'; Value = (& $Call); Code = $null }
    }
    catch {
        $code = Get-ProtAwsErrorCode $_
        if ($code -match 'NotFound|NoSuch|NotConfigured') {
            return @{ State = 'Absent'; Value = $null; Code = $code }
        }
        Add-ProtCollectionGap -AccountId $AccountId -Region $Region -Service $Service -Api $Api -ErrorCode $code -Message $_.Exception.Message -Impact $Impact
        $state = if ($code -match 'AccessDenied|Unauthorized|AuthFailure') { 'Denied' } else { 'Error' }
        return @{ State = $state; Value = $null; Code = $code }
    }
}

# ---------------------------------------------------------------------------
# Tool signature matching
# ---------------------------------------------------------------------------
function Get-ToolSignatureMatch {
    param([hashtable]$Tags, [string]$Text)

    $tagMap = if ($Tags) { $Tags } else { @{} }
    $best = $null
    foreach ($sig in $script:ToolSignatures) {
        # Bounded word matching prevents short product tokens such as 'nbu' or 'k10' from matching
        # inside unrelated words.
        $rx = "(?<![a-z0-9])(?:$($sig.Pattern))(?![a-z0-9])"
        $hit = $null
        foreach ($k in $tagMap.Keys) {
            $key = [string]$k
            $ns = if ($key -match '^([^:/]+)[:/]') { $Matches[1] } else { $null }
            if ($ns -and $ns -imatch $rx) { $hit = @{ Confidence = 'High'; Basis = 'tag-namespace'; Evidence = "tag key '$key'" }; break }
        }
        if (-not $hit) {
            foreach ($k in $tagMap.Keys) {
                $key = [string]$k
                if ($key -imatch $rx) { $hit = @{ Confidence = 'High'; Basis = 'tag-key'; Evidence = "tag key '$key'" }; break }
            }
        }
        if (-not $hit) {
            foreach ($k in $tagMap.Keys) {
                $v = [string]$tagMap[$k]
                if ($v -and $v -imatch $rx) { $hit = @{ Confidence = 'Medium'; Basis = 'tag-value'; Evidence = "tag '$k' = '$v'" }; break }
            }
        }
        if (-not $hit -and $Text -and $Text -imatch $rx) {
            $snippet = if ($Text.Length -gt 90) { $Text.Substring(0, 90) + '...' } else { $Text }
            $hit = @{ Confidence = 'Medium'; Basis = 'text'; Evidence = "text '$snippet'" }
        }
        if ($hit) {
            $hit.Tool = $sig.Tool
            if (-not $best -or $script:ConfidenceRank[$hit.Confidence] -gt $script:ConfidenceRank[$best.Confidence]) { $best = $hit }
            if ($best.Confidence -eq 'High') { break }
        }
    }
    return $best
}

function Get-CandidateToolNamespace {
    param([hashtable]$Tags)
    if (-not $Tags) { return $null }
    foreach ($k in $Tags.Keys) {
        $key = [string]$k
        if ($key -notmatch '^([^:/]+)[:/].') { continue }
        $ns = $Matches[1]
        if ($script:NonToolNamespaces -contains $ns.ToLowerInvariant()) { continue }
        return $ns
    }
    return $null
}

function Get-BackupIntentTagKey {
    param([hashtable]$Tags)
    if (-not $Tags) { return $null }
    foreach ($k in $Tags.Keys) {
        $key = [string]$k
        if ($key -imatch '^aws:') { continue }
        if ($key -imatch $script:BackupIntentKeyPattern) { return $key }
    }
    return $null
}

function Get-SnapshotCadence {
    param($Times)
    $sorted = @(@($Times) | Where-Object { $_ } | Sort-Object)
    if ($sorted.Count -lt 3) { return $null }

    $gaps = @()
    for ($i = 1; $i -lt $sorted.Count; $i++) { $gaps += ([datetime]$sorted[$i] - [datetime]$sorted[$i - 1]).TotalHours }
    $gaps = @($gaps | Where-Object { $_ -gt 0 })
    if ($gaps.Count -lt 2) { return $null }

    $ordered = @($gaps | Sort-Object)
    $median = [double]$ordered[[int][math]::Floor($ordered.Count / 2)]
    if ($median -le 0) { return $null }

    # A gap counts as on schedule when it is within 25% of the median, or one hour, whichever is larger.
    $tolerance = [math]::Max(0.25 * $median, 1.0)
    $onSchedule = @($gaps | Where-Object { [math]::Abs($_ - $median) -le $tolerance }).Count
    $consistency = [math]::Round($onSchedule / $gaps.Count, 2)

    $label = if ($median -le 1.5) { 'hourly' }
             elseif ($median -le 8) { "every ~$([math]::Round($median,0)) hours" }
             elseif ($median -le 36) { 'daily' }
             elseif ($median -le 200) { 'weekly' }
             else { 'monthly or less often' }

    return [PSCustomObject]@{
        IntervalHours = [math]::Round($median, 1)
        Consistency   = $consistency
        SampleCount   = $sorted.Count
        Label         = $label
        IsScheduled   = ($consistency -ge 0.6)
    }
}

function Get-SnapshotAttribution {
    param($Snap)

    $tags = ConvertTo-ProtTagMap $Snap.Tags
    $desc = [string]$Snap.Description

    if ($tags.ContainsKey('aws:backup:source-resource') -or $desc -like 'This snapshot is created by the AWS Backup service*') {
        return [ordered]@{ Tool = 'AWS Backup'; Method = 'AWS Backup recovery point'; Confidence = 'High'; Basis = 'aws-api'
                           Evidence = 'AWS Backup tag or description marker'; PolicyDriven = $true }
    }
    if ($tags.ContainsKey('aws:dlm:lifecycle-policy-id') -or $tags.ContainsKey('dlm:managed')) {
        $policyId = [string]$tags['aws:dlm:lifecycle-policy-id']
        $ev = if ($policyId) { "DLM policy $policyId" } else { 'DLM tag marker' }
        return [ordered]@{ Tool = 'AWS DLM'; Method = 'DLM scheduled snapshot'; Confidence = 'High'; Basis = 'aws-api'
                           Evidence = $ev; PolicyDriven = $true }
    }

    $match = Get-ToolSignatureMatch -Tags $tags -Text $desc
    if ($match) {
        return [ordered]@{ Tool = $match.Tool; Method = 'EBS snapshot'; Confidence = $match.Confidence; Basis = $match.Basis
                           Evidence = $match.Evidence; PolicyDriven = $true }
    }

    if ($desc -match '^Created by CreateImage\((i-[0-9a-fA-F]+)\) for (ami-[0-9a-fA-F]+)') {
        return [ordered]@{ Tool = 'AMI (image-based)'; Method = 'AMI snapshot'; Confidence = 'High'; Basis = 'description'
                           Evidence = "AMI $($Matches[2]) of instance $($Matches[1])"; PolicyDriven = $false }
    }
    if ($desc -match '^Copied (for|snap-)') {
        return [ordered]@{ Tool = 'Unknown'; Method = 'Copied snapshot'; Confidence = 'Low'; Basis = 'description'
                           Evidence = 'description indicates a cross-region or cross-account copy'; PolicyDriven = $false }
    }

    $ns = Get-CandidateToolNamespace -Tags $tags
    if ($ns) {
        return [ordered]@{ Tool = "Unknown tool (tag namespace '$ns')"; Method = 'EBS snapshot'; Confidence = 'Low'; Basis = 'tag-namespace'
                           Evidence = "non-AWS tag namespace '$ns' suggests an external tool wrote this snapshot"; PolicyDriven = $true }
    }
    $intentKey = Get-BackupIntentTagKey -Tags $tags
    if ($intentKey) {
        return [ordered]@{ Tool = 'Unknown tool'; Method = 'EBS snapshot'; Confidence = 'Low'; Basis = 'tag-key'
                           Evidence = "backup-related tag key '$intentKey'"; PolicyDriven = $true }
    }

    return [ordered]@{ Tool = 'Unattributed'; Method = 'EBS snapshot (ad-hoc)'; Confidence = 'High'; Basis = 'none'
                       Evidence = 'no AWS Backup, DLM or tool markers found on the snapshot'; PolicyDriven = $false }
}

# ---------------------------------------------------------------------------
# Evidence collection
# Each account and region is read once and cached, so a run across hundreds of resources makes a
# fixed number of API calls rather than one set per resource.
# ---------------------------------------------------------------------------
function Get-ProtectionContext {
    param($Credential, [string]$Region, $AccountInfo)
    $key = "$($AccountInfo.Account)|$Region"
    if (-not $script:ProtectionContext.ContainsKey($key)) {
        $script:ProtectionContext[$key] = @{
            AccountId = [string]$AccountInfo.Account; Region = $Region
            BackupLoaded = $false; BackupAvailable = $false
            BackupProtected = @{}; BackupPlans = @(); BackupVaults = @(); BackupOptIn = @{}
            BackupJobsByArn = @{}; BackupJobStates = @{}; BackupJobTotal = 0; BackupJobProblemTotal = 0
            DlmLoaded = $false; DlmAvailable = $false; DlmPolicies = @()
            SnapLoaded = $false; SnapshotsAvailable = $false; SnapshotsByVolume = @{}
            SnapshotStats = @{ Count = 0; TotalGiB = 0.0; ByOrigin = @{} }
            RdsLoaded = $false; RdsIncomplete = $false
            RdsClusters = @{}; RdsSnapshots = @{}; RdsClusterSnapshots = @{}; RdsSnapshotCount = 0
        }
    }
    return $script:ProtectionContext[$key]
}

function Initialize-BackupContext {
    param($Ctx, $Credential)
    if ($Ctx.BackupLoaded) { return }
    $Ctx.BackupLoaded = $true
    $region = $Ctx.Region; $acct = $Ctx.AccountId

    if (-not (Get-Command Get-BAKProtectedResourceList -ErrorAction SilentlyContinue)) {
        Add-ProtCollectionGap -AccountId $acct -Region $region -Service 'AWSBackup' -Api 'Module AWS.Tools.Backup' -ErrorCode 'ModuleMissing' `
            -Message 'AWS.Tools.Backup is not installed.' `
            -Impact 'AWS Backup coverage could not be determined. Resources with no other protection evidence are reported as NotAssessed rather than Unprotected.'
        return
    }

    $cp = @{ Region = $region; ErrorAction = 'Stop' }
    if ($Credential) { $cp.Credential = $Credential }
    $impact = 'AWS Backup coverage could not be determined. Resources with no other protection evidence are reported as NotAssessed rather than Unprotected.'

    try {
        foreach ($r in @(Get-BAKProtectedResourceList @cp)) {
            if ($r.ResourceArn) {
                $Ctx.BackupProtected[[string]$r.ResourceArn] = @{ LastBackupTime = (Get-ProtUtcProp $r 'LastBackupTime'); ResourceType = [string]$r.ResourceType }
            }
        }
        $Ctx.BackupAvailable = $true
    }
    catch {
        Add-ProtCollectionGap -AccountId $acct -Region $region -Service 'AWSBackup' -Api 'backup:ListProtectedResources' -ErrorCode (Get-ProtAwsErrorCode $_) -Message $_.Exception.Message -Impact $impact
        return
    }

    try {
        $plans = [System.Collections.ArrayList]::new()
        foreach ($pl in @(Get-BAKBackupPlanList @cp)) {
            $rules = [System.Collections.ArrayList]::new()
            try {
                $detail = Get-BAKBackupPlan -BackupPlanId $pl.BackupPlanId @cp
                $bp = Get-ProtInner $detail 'BackupPlan'
                foreach ($rule in @($bp.Rules)) {
                    $copies = @(@($rule.CopyActions) | Where-Object { $_ } | ForEach-Object { [string]$_.DestinationBackupVaultArn })
                    [void]$rules.Add([ordered]@{
                        ruleName = [string]$rule.RuleName
                        schedule = [string]$rule.ScheduleExpression
                        targetVault = [string]$rule.TargetBackupVaultName
                        deleteAfterDays = if ($rule.Lifecycle) { $rule.Lifecycle.DeleteAfterDays } else { $null }
                        moveToColdStorageAfterDays = if ($rule.Lifecycle) { $rule.Lifecycle.MoveToColdStorageAfterDays } else { $null }
                        continuousBackup = [bool]$rule.EnableContinuousBackup
                        copyDestinations = $copies
                    })
                }
            } catch {
                Add-ProtCollectionGap -AccountId $acct -Region $region -Service 'AWSBackup' -Api 'backup:GetBackupPlan' -ErrorCode (Get-ProtAwsErrorCode $_) -Message $_.Exception.Message -Impact 'Backup plan rules (schedule, retention, copy actions) are not reported.'
            }
            [void]$plans.Add([ordered]@{ planId = [string]$pl.BackupPlanId; planName = [string]$pl.BackupPlanName; rules = @($rules) })
        }
        $Ctx.BackupPlans = @($plans)
    } catch {
        Add-ProtCollectionGap -AccountId $acct -Region $region -Service 'AWSBackup' -Api 'backup:ListBackupPlans' -ErrorCode (Get-ProtAwsErrorCode $_) -Message $_.Exception.Message -Impact 'Backup plans are not reported.'
    }

    try {
        $Ctx.BackupVaults = @(Get-BAKBackupVaultList @cp | ForEach-Object {
            [ordered]@{
                vaultName = [string]$_.BackupVaultName
                recoveryPoints = [int64]$_.NumberOfRecoveryPoints
                locked = [bool]$_.Locked
                minRetentionDays = $_.MinRetentionDays
                maxRetentionDays = $_.MaxRetentionDays
                encryptionKeyArn = [string]$_.EncryptionKeyArn
            }
        })
    } catch {
        Add-ProtCollectionGap -AccountId $acct -Region $region -Service 'AWSBackup' -Api 'backup:ListBackupVaults' -ErrorCode (Get-ProtAwsErrorCode $_) -Message $_.Exception.Message -Impact 'Backup vault lock and immutability status are not reported.'
    }

    try {
        $rs = Get-BAKRegionSetting @cp
        $pref = Get-ProtInner $rs 'ResourceTypeOptInPreference'
        if ($pref -and $pref.Keys) { foreach ($k in $pref.Keys) { $Ctx.BackupOptIn[[string]$k] = [bool]$pref[$k] } }
    } catch {
        Add-ProtCollectionGap -AccountId $acct -Region $region -Service 'AWSBackup' -Api 'backup:DescribeRegionSettings' -ErrorCode (Get-ProtAwsErrorCode $_) -Message $_.Exception.Message -Impact 'Resource type opt-in status is not reported.'
    }

    try {
        $since = (Get-Date).ToUniversalTime().AddDays(-30)
        $jp = $cp.Clone()
        $jobParams = (Get-Command Get-BAKBackupJobList).Parameters.Keys
        if ($jobParams -contains 'UtcByCreatedAfter') { $jp.UtcByCreatedAfter = $since } else { $jp.ByCreatedAfter = $since }
        foreach ($j in @(Get-BAKBackupJobList @jp)) {
            $state = ([string]$j.State).ToUpperInvariant()
            $Ctx.BackupJobTotal++
            if (-not $Ctx.BackupJobStates.ContainsKey($state)) { $Ctx.BackupJobStates[$state] = 0 }
            $Ctx.BackupJobStates[$state]++
            $arn = [string]$j.ResourceArn
            if (-not $arn) { continue }
            if (-not $Ctx.BackupJobsByArn.ContainsKey($arn)) {
                $Ctx.BackupJobsByArn[$arn] = @{ FailedCount = 0; LastFailureUtc = $null; LastFailureMessage = $null; LastFailureState = $null; LastSuccessUtc = $null }
            }
            $entry = $Ctx.BackupJobsByArn[$arn]
            $created = Get-ProtUtcProp $j 'CreationDate'
            if ($state -in @('FAILED','EXPIRED','ABORTED','PARTIAL')) {
                $Ctx.BackupJobProblemTotal++
                $entry.FailedCount++
                if ($null -eq $entry.LastFailureUtc -or ($created -and $created -gt $entry.LastFailureUtc)) {
                    $entry.LastFailureUtc = $created
                    $entry.LastFailureMessage = [string]$j.StatusMessage
                    $entry.LastFailureState = $state
                }
            } elseif ($state -eq 'COMPLETED') {
                $entry.LastSuccessUtc = Get-ProtLaterTime $entry.LastSuccessUtc $created
            }
        }
    } catch {
        Add-ProtCollectionGap -AccountId $acct -Region $region -Service 'AWSBackup' -Api 'backup:ListBackupJobs' -ErrorCode (Get-ProtAwsErrorCode $_) -Message $_.Exception.Message -Impact 'Recent AWS Backup job failures are not reported.'
    }
}

function Initialize-DlmContext {
    param($Ctx, $Credential)
    if ($Ctx.DlmLoaded) { return }
    $Ctx.DlmLoaded = $true
    $region = $Ctx.Region; $acct = $Ctx.AccountId
    if (-not (Get-Command Get-DLMLifecyclePolicySummary -ErrorAction SilentlyContinue)) {
        Add-ProtCollectionGap -AccountId $acct -Region $region -Service 'DLM' -Api 'Module AWS.Tools.DLM' -ErrorCode 'ModuleMissing' `
            -Message 'AWS.Tools.DLM is not installed.' `
            -Impact 'DLM policies are not listed. Snapshots created by DLM are still recognized by their aws:dlm tags.'
        return
    }
    $cp = @{ Region = $region; ErrorAction = 'Stop' }
    if ($Credential) { $cp.Credential = $Credential }
    try {
        $policies = [System.Collections.ArrayList]::new()
        foreach ($p in @(Get-DLMLifecyclePolicySummary @cp)) {
            $pol = $null
            try { $pol = Get-ProtInner (Get-DLMLifecyclePolicy -PolicyId $p.PolicyId @cp) 'Policy' } catch { }
            $pd = if ($pol) { $pol.PolicyDetails } else { $null }
            $schedules = @()
            if ($pd -and $pd.Schedules) {
                foreach ($s in @($pd.Schedules)) {
                    $schedules += [ordered]@{
                        name = [string]$s.Name
                        interval = if ($s.CreateRule) { "$($s.CreateRule.Interval) $($s.CreateRule.IntervalUnit)" } else { $null }
                        retainCount = if ($s.RetainRule) { $s.RetainRule.Count } else { $null }
                        crossRegionCopy = [bool](@($s.CrossRegionCopyRules).Count -gt 0)
                    }
                }
            }
            [void]$policies.Add([ordered]@{
                policyId = [string]$p.PolicyId
                description = [string]$p.Description
                state = [string]$p.State
                policyType = [string]$p.PolicyType
                statusMessage = if ($pol) { [string]$pol.StatusMessage } else { $null }
                resourceTypes = if ($pd) { @($pd.ResourceTypes | ForEach-Object { [string]$_ }) } else { @() }
                targetTags = if ($pd) { @($pd.TargetTags | ForEach-Object { "$($_.Key)=$($_.Value)" }) } else { @() }
                schedules = $schedules
            })
        }
        $Ctx.DlmPolicies = @($policies)
        $Ctx.DlmAvailable = $true
    } catch {
        Add-ProtCollectionGap -AccountId $acct -Region $region -Service 'DLM' -Api 'dlm:GetLifecyclePolicies' -ErrorCode (Get-ProtAwsErrorCode $_) -Message $_.Exception.Message -Impact 'DLM policies are not listed.'
    }
}

function Initialize-SnapshotContext {
    param($Ctx, $Credential)
    if ($Ctx.SnapLoaded) { return }
    $Ctx.SnapLoaded = $true
    $cp = @{ Region = $Ctx.Region; ErrorAction = 'Stop' }
    if ($Credential) { $cp.Credential = $Credential }
    try {
        foreach ($s in @(Get-EC2Snapshot -OwnerId 'self' -Filter @{ Name = 'status'; Values = 'completed' } @cp)) {
            $attr = Get-SnapshotAttribution $s
            $started = Get-ProtUtcProp $s 'StartTime'
            $size = if ($s.VolumeSize) { [double]$s.VolumeSize } else { 0.0 }
            $Ctx.SnapshotStats.Count++
            $Ctx.SnapshotStats.TotalGiB += $size
            $originKey = [string]$attr.Tool
            if (-not $Ctx.SnapshotStats.ByOrigin.ContainsKey($originKey)) { $Ctx.SnapshotStats.ByOrigin[$originKey] = 0 }
            $Ctx.SnapshotStats.ByOrigin[$originKey]++

            $vol = [string]$s.VolumeId
            if (-not $vol -or $vol -notlike 'vol-*') { continue }
            if (-not $Ctx.SnapshotsByVolume.ContainsKey($vol)) {
                $Ctx.SnapshotsByVolume[$vol] = @{ Count = 0; LatestUtc = $null; Attributions = [ordered]@{}; Times = [System.Collections.ArrayList]::new() }
            }
            $e = $Ctx.SnapshotsByVolume[$vol]
            $e.Count++
            $e.LatestUtc = Get-ProtLaterTime $e.LatestUtc $started
            $attrKey = "$($attr.Tool)|$($attr.Method)"
            if (-not $e.Attributions.Contains($attrKey)) { $e.Attributions[$attrKey] = $attr }
            # Cadence detection needs a representative sample rather than the full history.
            if ($started -and $e.Times.Count -lt 500) { [void]$e.Times.Add($started) }
        }
        $Ctx.SnapshotsAvailable = $true
    } catch {
        Add-ProtCollectionGap -AccountId $Ctx.AccountId -Region $Ctx.Region -Service 'EC2' -Api 'ec2:DescribeSnapshots' -ErrorCode (Get-ProtAwsErrorCode $_) -Message $_.Exception.Message `
            -Impact 'EBS snapshot evidence is unavailable; volumes without AWS Backup coverage are reported as NotAssessed.'
    }
}

function Initialize-RdsContext {
    param($Ctx, $Credential)
    if ($Ctx.RdsLoaded) { return }
    $Ctx.RdsLoaded = $true
    $cp = @{ Region = $Ctx.Region; ErrorAction = 'Stop' }
    if ($Credential) { $cp.Credential = $Credential }
    $acct = $Ctx.AccountId; $region = $Ctx.Region

    try {
        foreach ($c in @(Get-RDSDBCluster @cp)) { if ($c.DBClusterIdentifier) { $Ctx.RdsClusters[[string]$c.DBClusterIdentifier] = $c } }
    } catch {
        $Ctx.RdsIncomplete = $true
        Add-ProtCollectionGap -AccountId $acct -Region $region -Service 'RDS' -Api 'rds:DescribeDBClusters' -ErrorCode (Get-ProtAwsErrorCode $_) -Message $_.Exception.Message -Impact 'Aurora and Multi-AZ cluster backup settings fall back to instance values.'
    }

    $addSnap = {
        param($Map, [string]$Id, $Snap, [string]$SnapIdProperty)
        if (-not $Id) { return }
        if (-not $Map.ContainsKey($Id)) { $Map[$Id] = @{ ManualCount = 0; ManualLatest = $null; AutoCount = 0; AutoLatest = $null; BackupCount = 0; BackupLatest = $null; Tools = [ordered]@{} } }
        $e = $Map[$Id]
        $t = Get-ProtUtcProp $Snap 'SnapshotCreateTime'
        $type = ([string]$Snap.SnapshotType).ToLowerInvariant()
        switch ($type) {
            'manual'    { $e.ManualCount++; $e.ManualLatest = Get-ProtLaterTime $e.ManualLatest $t }
            'automated' { $e.AutoCount++; $e.AutoLatest = Get-ProtLaterTime $e.AutoLatest $t }
            'awsbackup' { $e.BackupCount++; $e.BackupLatest = Get-ProtLaterTime $e.BackupLatest $t }
        }
        # Third-party products identify themselves on manual snapshots, through the snapshot
        # identifier and its tags.
        if ($type -eq 'manual') {
            $snapId = [string]$Snap.$SnapIdProperty
            $tagMap = ConvertTo-ProtTagMap $Snap.TagList
            $match = Get-ToolSignatureMatch -Tags $tagMap -Text $snapId
            if ($match) {
                $key = [string]$match.Tool
                if (-not $e.Tools.Contains($key)) {
                    $e.Tools[$key] = [ordered]@{ Tool = $match.Tool; Confidence = $match.Confidence; Basis = $match.Basis; Evidence = $match.Evidence; LatestUtc = $t }
                } else {
                    $e.Tools[$key].LatestUtc = Get-ProtLaterTime $e.Tools[$key].LatestUtc $t
                }
            }
        }
    }

    try {
        foreach ($s in @(Get-RDSDBSnapshot @cp)) { $Ctx.RdsSnapshotCount++; & $addSnap $Ctx.RdsSnapshots ([string]$s.DBInstanceIdentifier) $s 'DBSnapshotIdentifier' }
    } catch {
        $Ctx.RdsIncomplete = $true
        Add-ProtCollectionGap -AccountId $acct -Region $region -Service 'RDS' -Api 'rds:DescribeDBSnapshots' -ErrorCode (Get-ProtAwsErrorCode $_) -Message $_.Exception.Message -Impact 'RDS snapshot evidence is unavailable.'
    }
    try {
        foreach ($s in @(Get-RDSDBClusterSnapshot @cp)) { $Ctx.RdsSnapshotCount++; & $addSnap $Ctx.RdsClusterSnapshots ([string]$s.DBClusterIdentifier) $s 'DBClusterSnapshotIdentifier' }
    } catch {
        $Ctx.RdsIncomplete = $true
        Add-ProtCollectionGap -AccountId $acct -Region $region -Service 'RDS' -Api 'rds:DescribeDBClusterSnapshots' -ErrorCode (Get-ProtAwsErrorCode $_) -Message $_.Exception.Message -Impact 'Aurora and Multi-AZ cluster snapshot evidence is unavailable.'
    }
}

# ---------------------------------------------------------------------------
# Protection record model
# ---------------------------------------------------------------------------
function New-ProtectionRecord {
    param([string]$Service, [string]$ResourceType, $AccountInfo, [string]$AccountAlias, [string]$Region,
          [string]$ResourceId, [string]$ResourceArn, [string]$ResourceName, [double]$SizeBytes, [string]$SizeSource, [string]$GroupId)
    return [PSCustomObject]@{
        Key = "$Service|$($AccountInfo.Account)|$Region|$ResourceId"
        Service = $Service; ResourceType = $ResourceType
        AccountId = [string]$AccountInfo.Account; AccountAlias = $AccountAlias; Region = $Region
        ResourceId = $ResourceId; ResourceName = $ResourceName; ResourceArn = $ResourceArn
        GroupId = if ($GroupId) { $GroupId } else { $ResourceArn }
        SizeBytes = $SizeBytes; SizeSource = $SizeSource
        Status = ''; NotAssessedReason = ''; EvidenceIncomplete = $false; Confidence = 'High'
        ProtectedBy = [System.Collections.ArrayList]::new()
        Findings = [System.Collections.ArrayList]::new()
        Limitations = [System.Collections.ArrayList]::new()
        Evidence = [ordered]@{}
        LastBackupUtc = $null; RetentionDays = $null; Inventory = $null
    }
}

function New-Mechanism {
    param([string]$Tool, [string]$Method, [string]$Confidence = 'High', [string]$Basis = 'aws-api', [string]$Evidence, [bool]$PolicyDriven = $true)
    return [ordered]@{
        tool = $Tool; method = $Method; confidence = $Confidence; basis = $Basis
        evidence = $Evidence; policyDriven = $PolicyDriven
        inferred = ($Basis -notin @('aws-api','config'))
    }
}

function Add-Mechanism {
    param($Record, $Mechanism)
    $key = "$($Mechanism.tool)|$($Mechanism.method)"
    foreach ($existing in $Record.ProtectedBy) {
        if ("$($existing.tool)|$($existing.method)" -eq $key) { return }
    }
    [void]$Record.ProtectedBy.Add($Mechanism)
}

function Format-MechanismText {
    param($Mechanisms)
    $parts = foreach ($m in @($Mechanisms)) {
        $suffix = if ($m.inferred) { " [inferred, $($m.confidence)]" } else { '' }
        "$($m.tool) - $($m.method)$suffix"
    }
    return (@($parts) -join '; ')
}

function Format-ToolText {
    param($Mechanisms)
    $tools = @($Mechanisms | ForEach-Object { $_.tool } | Select-Object -Unique)
    return ($tools -join '; ')
}

function Add-ProtectionFinding {
    param($Record, [string]$RuleId, [string]$Detail, [string]$Severity, $Evidence)
    $rule = $script:RuleCatalog[$RuleId]
    $sev = if ($Severity) { $Severity } else { $rule.defaultSeverity }
    [void]$Record.Findings.Add([ordered]@{
        ruleId = $RuleId; severity = $sev; title = $rule.title
        detail = $Detail; remediation = $rule.remediation; evidence = $Evidence
    })
}

function Add-BackupJobFindings {
    param($Record, $Ctx, [string[]]$Arns)
    foreach ($a in $Arns) {
        if (-not $a -or -not $Ctx.BackupJobsByArn.ContainsKey($a)) { continue }
        $j = $Ctx.BackupJobsByArn[$a]
        if ($j.FailedCount -le 0) { continue }
        $latestFailed = ($j.LastFailureUtc -and (-not $j.LastSuccessUtc -or $j.LastFailureUtc -gt $j.LastSuccessUtc))
        $rule = if ($latestFailed) { 'AWS-BKP-003' } else { 'AWS-BKP-006' }
        Add-ProtectionFinding -Record $Record -RuleId $rule `
            -Detail ("{0} AWS Backup job(s) failed, expired or aborted in the last 30 days. Last problem: {1} - {2}" -f $j.FailedCount, $j.LastFailureState, $j.LastFailureMessage) `
            -Evidence ([ordered]@{ resourceArn = $a; problemJobs = $j.FailedCount; lastProblemUtc = (Format-ProtIso $j.LastFailureUtc); lastProblemState = $j.LastFailureState; lastProblemMessage = $j.LastFailureMessage; lastSuccessUtc = (Format-ProtIso $j.LastSuccessUtc) })
    }
}

function Complete-ProtectionRecord {
    param($Record)
    if (-not $Record.Status) {
        $maxRank = -1
        foreach ($f in $Record.Findings) { $r = $script:SeverityRank[$f.severity]; if ($r -gt $maxRank) { $maxRank = $r } }
        if ($Record.ProtectedBy.Count -eq 0) {
            if ($Record.EvidenceIncomplete) {
                $Record.Status = 'NotAssessed'
                if (-not $Record.NotAssessedReason) { $Record.NotAssessedReason = 'No protection was found, but one or more evidence sources could not be read (see limitations and collectionGaps), so absence of protection is not confirmed.' }
            } else {
                $Record.Status = 'Unprotected'
            }
        }
        elseif ($maxRank -ge 3) { $Record.Status = 'AtRisk' }
        else { $Record.Status = 'Protected' }
        if ($Record.EvidenceIncomplete -and $Record.Status -ne 'NotAssessed') { $Record.Confidence = 'Medium' }
    }
    $script:ProtectionStore[$Record.Key] = $Record
    return $Record
}

function Add-ProtectionColumns {
    param($Object, $Record)
    $Record.Inventory = $Object
    $top = $Record.Findings | Sort-Object -Property @{ Expression = { $script:SeverityRank[$_.severity] }; Descending = $true } | Select-Object -First 1
    $cols = [ordered]@{
        ProtectionStatus  = $Record.Status
        ProtectedBy       = (Format-MechanismText $Record.ProtectedBy)
        DetectedTools     = (Format-ToolText $Record.ProtectedBy)
        LastBackupTimeUtc = (Format-ProtIso $Record.LastBackupUtc)
        BackupAgeHours    = (Get-ProtAgeHours $Record.LastBackupUtc)
        RetentionDays     = $Record.RetentionDays
        FindingCount      = $Record.Findings.Count
        HighestSeverity   = if ($top) { $top.severity } else { '' }
        TopFinding        = if ($top) { "$($top.ruleId): $($top.title)" } else { '' }
    }
    foreach ($k in $cols.Keys) { Add-Member -InputObject $Object -NotePropertyName $k -NotePropertyValue $cols[$k] -Force }
}

# ---------------------------------------------------------------------------
# EC2 / EBS
# ---------------------------------------------------------------------------
function Get-EbsVolumeCoverage {
    param($Ctx, $Volume, [string]$InstanceArn, [string]$Region, [string]$AccountId)
    $volId = [string]$Volume.VolumeId
    $arn = "arn:$(Get-ProtArnPartition):ec2:${Region}:${AccountId}:volume/$volId"
    $mech = [System.Collections.ArrayList]::new()
    $last = $null
    foreach ($candidate in @($arn, $InstanceArn)) {
        if ($candidate -and $Ctx.BackupProtected.ContainsKey($candidate)) {
            $scope = if ($candidate -eq $InstanceArn) { 'via parent EC2 instance' } else { 'volume is a protected resource' }
            [void]$mech.Add((New-Mechanism -Tool 'AWS Backup' -Method 'AWS Backup recovery point' -Confidence 'High' -Basis 'aws-api' -Evidence "AWS Backup protected resource ($scope)" -PolicyDriven $true))
            $last = Get-ProtLaterTime $last $Ctx.BackupProtected[$candidate].LastBackupTime
            break
        }
    }

    $snapCount = 0
    $cadence = $null
    if ($Ctx.SnapshotsByVolume.ContainsKey($volId)) {
        $s = $Ctx.SnapshotsByVolume[$volId]
        $snapCount = $s.Count
        $last = Get-ProtLaterTime $last $s.LatestUtc
        $cadence = Get-SnapshotCadence -Times $s.Times

        foreach ($attrKey in $s.Attributions.Keys) {
            $a = $s.Attributions[$attrKey]
            [void]$mech.Add((New-Mechanism -Tool $a.Tool -Method $a.Method -Confidence $a.Confidence -Basis $a.Basis -Evidence $a.Evidence -PolicyDriven ([bool]$a.PolicyDriven)))
        }

        # A regular cadence proves automation even when nothing identifies the tool.
        if ($cadence -and $cadence.IsScheduled) {
            if (@($mech | Where-Object { $_.policyDriven }).Count -eq 0) {
                [void]$mech.Add((New-Mechanism -Tool 'Unknown tool (unidentified automation)' -Method "Scheduled EBS snapshots ($($cadence.Label))" -Confidence 'Medium' -Basis 'cadence' `
                    -Evidence ("{0} snapshots at a consistent ~{1}h interval (consistency {2})" -f $cadence.SampleCount, $cadence.IntervalHours, $cadence.Consistency) -PolicyDriven $true))
            }
        }
    }

    return [PSCustomObject]@{
        VolumeId = $volId; Arn = $arn; SizeGiB = [double]$Volume.Size; Encrypted = [bool]$Volume.Encrypted
        Mechanisms = @($mech); LastBackupUtc = $last; SnapshotCount = $snapCount; Cadence = $cadence
        Covered = ($mech.Count -gt 0)
        PolicyDriven = (@($mech | Where-Object { $_.policyDriven }).Count -gt 0)
    }
}

function Add-EbsContextLimitations {
    param($Record, $Ctx)
    if (-not $Ctx.BackupAvailable) {
        $Record.EvidenceIncomplete = $true
        [void]$Record.Limitations.Add('AWS Backup coverage could not be read (module missing, access denied or error).')
    }
    if (-not $Ctx.SnapshotsAvailable) {
        $Record.EvidenceIncomplete = $true
        [void]$Record.Limitations.Add('EBS snapshot list could not be read.')
    }
    if (-not $Ctx.DlmAvailable) {
        [void]$Record.Limitations.Add('DLM policies could not be listed; DLM-created snapshots are still recognized by tag.')
    }
}

function Add-EbsAssessment {
    param($Record, $Coverage, [string]$Kind, [bool]$Running)
    $cov = @($Coverage)
    $covered = @($cov | Where-Object { $_.Covered })
    $uncovered = @($cov | Where-Object { -not $_.Covered })
    foreach ($c in $covered) { foreach ($m in $c.Mechanisms) { Add-Mechanism $Record $m } }

    $Record.Evidence['volumeCoverage'] = @($cov | ForEach-Object {
        [ordered]@{
            volumeId = $_.VolumeId; sizeGiB = $_.SizeGiB; encrypted = $_.Encrypted
            protectedBy = @($_.Mechanisms); snapshotCount = $_.SnapshotCount
            snapshotCadence = $(if ($_.Cadence) { [ordered]@{ label = $_.Cadence.Label; intervalHours = $_.Cadence.IntervalHours; consistency = $_.Cadence.Consistency; sampleCount = $_.Cadence.SampleCount; scheduled = $_.Cadence.IsScheduled } } else { $null })
            lastBackupUtc = (Format-ProtIso $_.LastBackupUtc)
        }
    })

    $uncoveredGiB = 0.0
    foreach ($u in $uncovered) { $uncoveredGiB += $u.SizeGiB }

    if ($covered.Count -eq 0) {
        $sev = if ($Kind -eq 'EC2') { if ($Running) { 'Critical' } else { 'High' } } else { 'Medium' }
        Add-ProtectionFinding -Record $Record -RuleId 'AWS-EBS-001' -Severity $sev `
            -Detail ("No AWS Backup recovery point, DLM snapshot or EBS snapshot was found for {0} volume(s) totalling {1} GiB." -f $uncovered.Count, $uncoveredGiB) `
            -Evidence ([ordered]@{ volumes = @($uncovered | ForEach-Object { $_.VolumeId }); totalGiB = $uncoveredGiB })
    }
    else {
        if ($uncovered.Count -gt 0) {
            Add-ProtectionFinding -Record $Record -RuleId 'AWS-EBS-002' `
                -Detail ("{0} of {1} volume(s) ({2} GiB) have no backup or snapshot." -f $uncovered.Count, $cov.Count, $uncoveredGiB) `
                -Evidence ([ordered]@{ unprotectedVolumes = @($uncovered | ForEach-Object { $_.VolumeId }); totalGiB = $uncoveredGiB })
        }
        $timed = @($covered | Where-Object { $_.LastBackupUtc })
        if ($timed.Count -gt 0) {
            $oldest = ($timed | Sort-Object -Property LastBackupUtc | Select-Object -First 1).LastBackupUtc
            $Record.LastBackupUtc = $oldest
            $age = Get-ProtAgeHours $oldest
            if ($age -gt ($script:ProtCfg.StaleDays * 24)) {
                Add-ProtectionFinding -Record $Record -RuleId 'AWS-EBS-003' -Detail ("Oldest 'latest backup' across covered volumes is {0} hours old (stale threshold {1} days)." -f $age, $script:ProtCfg.StaleDays) -Evidence ([ordered]@{ oldestLatestBackupUtc = (Format-ProtIso $oldest); ageHours = $age })
            }
            elseif ($age -gt $script:ProtCfg.FreshHours) {
                Add-ProtectionFinding -Record $Record -RuleId 'AWS-EBS-004' -Detail ("Oldest 'latest backup' across covered volumes is {0} hours old (freshness threshold {1} hours)." -f $age, $script:ProtCfg.FreshHours) -Evidence ([ordered]@{ oldestLatestBackupUtc = (Format-ProtIso $oldest); ageHours = $age })
            }
        }
        if (@($covered | Where-Object { $_.PolicyDriven }).Count -eq 0) {
            Add-ProtectionFinding -Record $Record -RuleId 'AWS-EBS-005' `
                -Detail ('Protection relies on: ' + (Format-MechanismText $Record.ProtectedBy) + '. No AWS Backup, DLM, identified backup tool or regular snapshot schedule was detected, so these copies appear to be ad-hoc.') `
                -Evidence ([ordered]@{ protectedBy = @($Record.ProtectedBy) })
        }
    }

    $unenc = @($cov | Where-Object { -not $_.Encrypted })
    if ($unenc.Count -gt 0) {
        Add-ProtectionFinding -Record $Record -RuleId 'AWS-EBS-006' -Detail ("{0} of {1} volume(s) are not encrypted." -f $unenc.Count, $cov.Count) -Evidence ([ordered]@{ unencryptedVolumes = @($unenc | ForEach-Object { $_.VolumeId }) })
    }
}

function Get-Ec2InstanceProtection {
    param($Item, $Volumes, $Credential, [string]$Region, $AccountInfo, [string]$AccountAlias, [double]$SizeBytes)
    $acct = [string]$AccountInfo.Account
    $arn = "arn:$(Get-ProtArnPartition):ec2:${Region}:${acct}:instance/$($Item.InstanceId)"
    $rec = New-ProtectionRecord -Service 'EC2' -ResourceType 'EC2 Instance' -AccountInfo $AccountInfo -AccountAlias $AccountAlias -Region $Region `
        -ResourceId ([string]$Item.InstanceId) -ResourceArn $arn -ResourceName ([string]$Item.InstanceId) -SizeBytes $SizeBytes -SizeSource 'ProvisionedEBS'
    try {
        $state = [string]$Item.State.Name
        $rec.Evidence['instanceState'] = $state
        $ebsDevices = @(@($Item.BlockDeviceMappings) | Where-Object { $_ -and $_.Ebs })
        $vols = @($Volumes)
        if ($ebsDevices.Count -eq 0) {
            $rec.Status = 'NotApplicable'
            $rec.NotAssessedReason = 'Instance has no EBS volumes (instance-store only), so there is nothing for EBS backup to protect.'
            return (Complete-ProtectionRecord $rec)
        }
        if ($vols.Count -eq 0) {
            $rec.Status = 'NotAssessed'
            $rec.NotAssessedReason = 'EBS volumes could not be described (see warnings in the log).'
            return (Complete-ProtectionRecord $rec)
        }
        if ($vols.Count -lt $ebsDevices.Count) {
            [void]$rec.Limitations.Add("Only $($vols.Count) of $($ebsDevices.Count) EBS volumes could be described.")
            $rec.EvidenceIncomplete = $true
        }
        $ctx = Get-ProtectionContext -Credential $Credential -Region $Region -AccountInfo $AccountInfo
        Initialize-BackupContext -Ctx $ctx -Credential $Credential
        Initialize-SnapshotContext -Ctx $ctx -Credential $Credential
        Initialize-DlmContext -Ctx $ctx -Credential $Credential
        Add-EbsContextLimitations -Record $rec -Ctx $ctx

        $coverage = @($vols | ForEach-Object { Get-EbsVolumeCoverage -Ctx $ctx -Volume $_ -InstanceArn $arn -Region $Region -AccountId $acct })
        Add-EbsAssessment -Record $rec -Coverage $coverage -Kind 'EC2' -Running ($state -eq 'running')
        Add-BackupJobFindings -Record $rec -Ctx $ctx -Arns (@($arn) + @($coverage | ForEach-Object { $_.Arn }))
    }
    catch {
        $rec.Status = 'NotAssessed'
        $rec.NotAssessedReason = "Protection assessment failed: $($_.Exception.Message)"
    }
    return (Complete-ProtectionRecord $rec)
}

function Get-UnattachedVolumeProtection {
    param($Item, $Credential, [string]$Region, $AccountInfo, [string]$AccountAlias, [double]$SizeBytes)
    $acct = [string]$AccountInfo.Account
    $arn = "arn:$(Get-ProtArnPartition):ec2:${Region}:${acct}:volume/$($Item.VolumeId)"
    $rec = New-ProtectionRecord -Service 'UnattachedVolumes' -ResourceType 'EBS Volume (unattached)' -AccountInfo $AccountInfo -AccountAlias $AccountAlias -Region $Region `
        -ResourceId ([string]$Item.VolumeId) -ResourceArn $arn -ResourceName ([string]$Item.VolumeId) -SizeBytes $SizeBytes -SizeSource 'ProvisionedEBS'
    try {
        $rec.Evidence['attachment'] = 'Volume is not attached to any instance (status: available).'
        $ctx = Get-ProtectionContext -Credential $Credential -Region $Region -AccountInfo $AccountInfo
        Initialize-BackupContext -Ctx $ctx -Credential $Credential
        Initialize-SnapshotContext -Ctx $ctx -Credential $Credential
        Initialize-DlmContext -Ctx $ctx -Credential $Credential
        Add-EbsContextLimitations -Record $rec -Ctx $ctx
        $coverage = @(Get-EbsVolumeCoverage -Ctx $ctx -Volume $Item -InstanceArn $null -Region $Region -AccountId $acct)
        Add-EbsAssessment -Record $rec -Coverage $coverage -Kind 'VOL' -Running $false
        Add-BackupJobFindings -Record $rec -Ctx $ctx -Arns @($arn)
    }
    catch {
        $rec.Status = 'NotAssessed'
        $rec.NotAssessedReason = "Protection assessment failed: $($_.Exception.Message)"
    }
    return (Complete-ProtectionRecord $rec)
}

# ---------------------------------------------------------------------------
# RDS / Aurora
# ---------------------------------------------------------------------------
function Get-RdsInstanceProtection {
    param($Item, $Credential, [string]$Region, $AccountInfo, [string]$AccountAlias, [double]$SizeBytes)
    $acct = [string]$AccountInfo.Account
    $id = [string]$Item.DBInstanceIdentifier
    $arn = [string]$Item.DBInstanceArn
    $clusterId = [string]$Item.DBClusterIdentifier
    $isAurora = ([string]$Item.Engine -match '^(?i:aurora)')
    $group = if ($clusterId) { "arn:$(Get-ProtArnPartition):rds:${Region}:${acct}:cluster:$clusterId" } else { $arn }

    # Aurora cluster members share a single storage volume. It is counted once per cluster so that
    # protection totals are not multiplied by the number of instances in the cluster.
    $sizeSource = if ($isAurora) { 'AuroraClusterStorage' } else { 'ProvisionedAllocatedStorage' }
    $effectiveBytes = $SizeBytes
    if ($isAurora -and $clusterId) {
        $auroraKey = "$acct|$Region|$clusterId"
        if ($script:AuroraSizeCounted.ContainsKey($auroraKey)) {
            $effectiveBytes = 0.0
            $sizeSource = "AuroraClusterSharedStorage (counted on $($script:AuroraSizeCounted[$auroraKey]))"
        } else {
            $script:AuroraSizeCounted[$auroraKey] = $id
        }
    }

    $rec = New-ProtectionRecord -Service 'RDS' -ResourceType $(if ($clusterId) { 'RDS/Aurora DB Instance (cluster member)' } else { 'RDS DB Instance' }) `
        -AccountInfo $AccountInfo -AccountAlias $AccountAlias -Region $Region -ResourceId $id -ResourceArn $arn -ResourceName $id `
        -SizeBytes $effectiveBytes -SizeSource $sizeSource -GroupId $group
    try {
        $ctx = Get-ProtectionContext -Credential $Credential -Region $Region -AccountInfo $AccountInfo
        Initialize-BackupContext -Ctx $ctx -Credential $Credential
        Initialize-RdsContext -Ctx $ctx -Credential $Credential
        if (-not $ctx.BackupAvailable) {
            $rec.EvidenceIncomplete = $true
            [void]$rec.Limitations.Add('AWS Backup coverage could not be read (module missing, access denied or error).')
        }
        if ($ctx.RdsIncomplete) {
            $rec.EvidenceIncomplete = $true
            [void]$rec.Limitations.Add('RDS snapshot or cluster lists could not be fully read.')
        }

        $cl = if ($clusterId -and $ctx.RdsClusters.ContainsKey($clusterId)) { $ctx.RdsClusters[$clusterId] } else { $null }
        $src = if ($cl) { $cl } else { $Item }
        $retention = if ($null -ne $src.BackupRetentionPeriod) { [int]$src.BackupRetentionPeriod } else { 0 }
        $rec.RetentionDays = $retention
        $isReplica = [bool]$Item.ReadReplicaSourceDBInstanceIdentifier
        $status = [string]$Item.DBInstanceStatus
        $deletionProtection = [bool]$src.DeletionProtection
        $encrypted = [bool]$src.StorageEncrypted

        $snap = if ($clusterId) { $ctx.RdsClusterSnapshots[$clusterId] } else { $ctx.RdsSnapshots[$id] }
        $manualCount = if ($snap) { $snap.ManualCount } else { 0 }
        $autoCount = if ($snap) { $snap.AutoCount } else { 0 }

        $last = $null
        $restorable = Get-ProtUtcProp $src 'LatestRestorableTime'
        if ($retention -gt 0) {
            Add-Mechanism $rec (New-Mechanism -Tool 'AWS native (RDS)' -Method 'Automated backups + point-in-time recovery' -Confidence 'High' -Basis 'config' -Evidence "BackupRetentionPeriod = $retention day(s)" -PolicyDriven $true)
            $last = Get-ProtLaterTime $last $restorable
            if ($snap) { $last = Get-ProtLaterTime $last $snap.AutoLatest }
        }
        if ($manualCount -gt 0) {
            $namedTool = $false
            if ($snap -and $snap.Tools.Count -gt 0) {
                foreach ($k in $snap.Tools.Keys) {
                    $t = $snap.Tools[$k]
                    Add-Mechanism $rec (New-Mechanism -Tool $t.Tool -Method 'RDS manual snapshot' -Confidence $t.Confidence -Basis $t.Basis -Evidence $t.Evidence -PolicyDriven $true)
                    $last = Get-ProtLaterTime $last $t.LatestUtc
                    $namedTool = $true
                }
            }
            if (-not $namedTool) {
                Add-Mechanism $rec (New-Mechanism -Tool 'Unattributed' -Method 'RDS manual snapshot (ad-hoc)' -Confidence 'High' -Basis 'none' -Evidence "$manualCount manual snapshot(s) with no tool markers" -PolicyDriven $false)
            }
            $last = Get-ProtLaterTime $last $snap.ManualLatest
        }
        $bak = $null
        foreach ($cand in @($arn, $(if ($cl) { [string]$cl.DBClusterArn } else { $null }))) {
            if ($cand -and $ctx.BackupProtected.ContainsKey($cand)) { $bak = $ctx.BackupProtected[$cand] }
        }
        if ($bak) {
            Add-Mechanism $rec (New-Mechanism -Tool 'AWS Backup' -Method 'AWS Backup recovery point' -Confidence 'High' -Basis 'aws-api' -Evidence 'AWS Backup protected resource' -PolicyDriven $true)
            $last = Get-ProtLaterTime $last $bak.LastBackupTime
        }
        elseif ($snap -and $snap.BackupCount -gt 0) {
            Add-Mechanism $rec (New-Mechanism -Tool 'AWS Backup' -Method 'AWS Backup recovery point' -Confidence 'High' -Basis 'aws-api' -Evidence "$($snap.BackupCount) awsbackup-type snapshot(s)" -PolicyDriven $true)
            $last = Get-ProtLaterTime $last $snap.BackupLatest
        }
        $rec.LastBackupUtc = $last

        $rec.Evidence['engine'] = [string]$Item.Engine
        $rec.Evidence['dbInstanceStatus'] = $status
        $rec.Evidence['clusterId'] = $clusterId
        $rec.Evidence['isReadReplica'] = $isReplica
        $rec.Evidence['multiAZ'] = [bool]$src.MultiAZ
        $rec.Evidence['backupRetentionDays'] = $retention
        $rec.Evidence['preferredBackupWindow'] = [string]$src.PreferredBackupWindow
        $rec.Evidence['latestRestorableUtc'] = Format-ProtIso $restorable
        $rec.Evidence['earliestRestorableUtc'] = if ($cl) { Format-ProtIso (Get-ProtUtcProp $cl 'EarliestRestorableTime') } else { $null }
        $rec.Evidence['automatedSnapshotCount'] = $autoCount
        $rec.Evidence['manualSnapshotCount'] = $manualCount
        $rec.Evidence['awsBackupLastBackupUtc'] = if ($bak) { Format-ProtIso $bak.LastBackupTime } else { $null }
        $rec.Evidence['deletionProtection'] = $deletionProtection
        $rec.Evidence['storageEncrypted'] = $encrypted
        # Cross-region automated backup replication is an instance-level setting. Aurora and
        # Multi-AZ clusters achieve off-region copies through AWS Backup copy actions instead.
        $crrReplications = @()
        $crrProp = $Item.PSObject.Properties['DBInstanceAutomatedBackupsReplications']
        if ($crrProp -and $crrProp.Value) {
            $crrReplications = @($crrProp.Value | ForEach-Object { [string]$_.DBInstanceAutomatedBackupsArn } | Where-Object { $_ })
        }
        $crrEnabled = ($crrReplications.Count -gt 0)
        if ($crrEnabled) {
            Add-Mechanism $rec (New-Mechanism -Tool 'AWS native (RDS)' -Method 'Cross-region automated backup replication' -Confidence 'High' -Basis 'config' `
                -Evidence ("replicating to: {0}" -f ($crrReplications -join ', ')) -PolicyDriven $true)
        }

        # Does any AWS Backup plan in this region copy to another region or account?
        $planCopyDestinations = @()
        foreach ($pl in $ctx.BackupPlans) {
            foreach ($rule in @($pl.rules)) { $planCopyDestinations += @($rule.copyDestinations) }
        }
        $planCopyDestinations = @($planCopyDestinations | Where-Object { $_ } | Select-Object -Unique)

        $rec.Evidence['crossRegionBackupReplication'] = [ordered]@{
            enabled = $crrEnabled
            destinations = $crrReplications
            awsBackupCopyDestinations = $planCopyDestinations
            note = 'Instance-level replication comes from DBInstanceAutomatedBackupsReplications. Aurora/Multi-AZ clusters achieve off-region copies through AWS Backup copy actions instead.'
        }
        $rec.Evidence['protectionScope'] = if ($clusterId) { 'Cluster - backup settings and storage are shared by all cluster members' } else { 'Instance' }

        if ($retention -gt 0 -and -not $crrEnabled -and $planCopyDestinations.Count -eq 0 -and -not $isReplica) {
            Add-ProtectionFinding -Record $rec -RuleId 'AWS-RDS-007' `
                -Detail 'Automated backups are retained only in the source region: no cross-region replication and no AWS Backup copy action to another region or account.' `
                -Evidence ([ordered]@{ crossRegionReplication = $false; awsBackupCopyDestinations = 0; backupRetentionDays = $retention })
        }

        if ($retention -eq 0) {
            $sev = if ($isReplica) { 'Low' } elseif ($rec.ProtectedBy.Count -eq 0) { 'Critical' } else { 'High' }
            $detail = if ($isReplica) { 'Read replica with automated backups disabled; it can be rebuilt from its source instance.' } else { 'BackupRetentionPeriod is 0: no automated backups and no point-in-time recovery.' }
            Add-ProtectionFinding -Record $rec -RuleId 'AWS-RDS-001' -Severity $sev -Detail $detail -Evidence ([ordered]@{ backupRetentionDays = 0; otherProtection = @($rec.ProtectedBy) })
        }
        elseif ($retention -lt $script:ProtCfg.MinRetentionDays) {
            Add-ProtectionFinding -Record $rec -RuleId 'AWS-RDS-002' -Detail ("Automated backup retention is {0} day(s); minimum threshold is {1}." -f $retention, $script:ProtCfg.MinRetentionDays) -Evidence ([ordered]@{ backupRetentionDays = $retention; minimumDays = $script:ProtCfg.MinRetentionDays })
        }
        if (-not $deletionProtection -and -not $isReplica) {
            Add-ProtectionFinding -Record $rec -RuleId 'AWS-RDS-003' -Detail 'Deletion protection is off; deleting the instance also deletes its automated backups.' -Evidence ([ordered]@{ deletionProtection = $false })
        }
        if ($last -and $status -ne 'stopped') {
            $age = Get-ProtAgeHours $last
            if ($age -gt ($script:ProtCfg.StaleDays * 24)) {
                Add-ProtectionFinding -Record $rec -RuleId 'AWS-RDS-004' -Severity 'High' -Detail ("Latest recovery point is {0} hours old (stale threshold {1} days)." -f $age, $script:ProtCfg.StaleDays) -Evidence ([ordered]@{ latestRecoveryPointUtc = (Format-ProtIso $last); ageHours = $age })
            }
            elseif ($age -gt $script:ProtCfg.FreshHours) {
                Add-ProtectionFinding -Record $rec -RuleId 'AWS-RDS-004' -Detail ("Latest recovery point is {0} hours old (freshness threshold {1} hours)." -f $age, $script:ProtCfg.FreshHours) -Evidence ([ordered]@{ latestRecoveryPointUtc = (Format-ProtIso $last); ageHours = $age })
            }
        }
        if (-not $encrypted) {
            Add-ProtectionFinding -Record $rec -RuleId 'AWS-RDS-005' -Detail 'Storage encryption is not enabled.' -Evidence ([ordered]@{ storageEncrypted = $false })
        }
        if ($status -in @('storage-full','failed','incompatible-restore','incompatible-parameters','incompatible-network','restore-error')) {
            Add-ProtectionFinding -Record $rec -RuleId 'AWS-RDS-006' -Detail "Instance status is '$status'." -Evidence ([ordered]@{ dbInstanceStatus = $status })
        }
        $jobArns = @($arn)
        if ($cl -and $cl.DBClusterArn) { $jobArns += [string]$cl.DBClusterArn }
        Add-BackupJobFindings -Record $rec -Ctx $ctx -Arns $jobArns
    }
    catch {
        $rec.Status = 'NotAssessed'
        $rec.NotAssessedReason = "Protection assessment failed: $($_.Exception.Message)"
    }
    return (Complete-ProtectionRecord $rec)
}

# ---------------------------------------------------------------------------
# S3
# ---------------------------------------------------------------------------

function Read-S3BucketConfiguration {
    # Reads the bucket settings that determine whether deleted or overwritten objects can be
    # recovered. Each setting is read separately: a setting that is genuinely not configured is a
    # valid answer, whereas a denied or failed call is recorded as a collection gap so that it is
    # never reported as an absence of protection.
    param([string]$BucketName, [string]$Region, $Credential, [string]$AccountId)

    $cp = @{ BucketName = $BucketName; Region = $Region; ErrorAction = 'Stop' }
    if ($Credential) { $cp.Credential = $Credential }

    $vp = Invoke-ProtectionProbe -AccountId $AccountId -Region $Region -Service 'S3' -Api 's3:GetBucketVersioning' -Impact 'Versioning state unknown; buckets without other protection are reported as NotAssessed.' -Call { Get-S3BucketVersioning @cp }
    $op = Invoke-ProtectionProbe -AccountId $AccountId -Region $Region -Service 'S3' -Api 's3:GetObjectLockConfiguration' -Impact 'Object Lock state unknown.' -Call { Get-S3ObjectLockConfiguration @cp }
    $rp = Invoke-ProtectionProbe -AccountId $AccountId -Region $Region -Service 'S3' -Api 's3:GetReplicationConfiguration' -Impact 'Replication state unknown.' -Call { Get-S3BucketReplication @cp }
    $lp = Invoke-ProtectionProbe -AccountId $AccountId -Region $Region -Service 'S3' -Api 's3:GetLifecycleConfiguration' -Impact 'Lifecycle rules that shorten version retention are not evaluated.' -Call { Get-S3LifecycleConfiguration @cp }
    $pp = Invoke-ProtectionProbe -AccountId $AccountId -Region $Region -Service 'S3' -Api 's3:GetBucketPublicAccessBlock' -Impact 'Public access block state unknown.' -Call { Get-S3PublicAccessBlock @cp }
    $ep = Invoke-ProtectionProbe -AccountId $AccountId -Region $Region -Service 'S3' -Api 's3:GetEncryptionConfiguration' -Impact 'Default bucket encryption state unknown.' -Call { Get-S3BucketEncryption @cp }
    $tp = Invoke-ProtectionProbe -AccountId $AccountId -Region $Region -Service 'S3' -Api 's3:GetBucketTagging' -Impact 'Bucket tags unavailable; a third-party backup tool managing this bucket cannot be identified.' -Call { Get-S3BucketTagging @cp }

    # Versioning, Object Lock and replication determine recoverability. If one of those cannot be
    # read the assessment is incomplete; the remaining settings only add supporting detail.
    $limitations = [System.Collections.ArrayList]::new()
    $incomplete = $false
    foreach ($probe in @($vp, $op, $rp)) {
        if ($probe.State -in @('Denied','Error')) {
            $incomplete = $true
            [void]$limitations.Add("A required S3 configuration call failed ($($probe.Code)).")
        }
    }
    foreach ($probe in @($lp, $pp, $ep, $tp)) {
        if ($probe.State -in @('Denied','Error')) { [void]$limitations.Add("An optional S3 configuration call failed ($($probe.Code)).") }
    }

    $vStatus = 'Unknown'; $mfaDelete = $false
    if ($vp.State -eq 'Ok') {
        $vc = Get-ProtInner $vp.Value 'VersioningConfig'
        $vStatus = if ($vc -and $vc.Status) { [string]$vc.Status } else { 'Off' }
        $mfaDelete = [bool]($vc -and $vc.EnableMfaDelete)
    }

    $lockEnabled = $false; $lockMode = $null; $lockDays = $null
    if ($op.State -eq 'Ok' -and $op.Value) {
        $olc = Get-ProtInner $op.Value 'ObjectLockConfiguration'
        $lockEnabled = ([string]$olc.ObjectLockEnabled -eq 'Enabled')
        if ($olc.Rule -and $olc.Rule.DefaultRetention) {
            $lockMode = [string]$olc.Rule.DefaultRetention.Mode
            $lockDays = if ($olc.Rule.DefaultRetention.Days) { [int]$olc.Rule.DefaultRetention.Days } elseif ($olc.Rule.DefaultRetention.Years) { [int]$olc.Rule.DefaultRetention.Years * 365 } else { $null }
        }
    }

    $repRules = @(); $repEnabled = @(); $repDisabled = @()
    if ($rp.State -eq 'Ok' -and $rp.Value) {
        $rc = Get-ProtInner $rp.Value 'Configuration'
        $repRules = @($rc.Rules)
        $repEnabled = @($repRules | Where-Object { ([string]$_.Status) -eq 'Enabled' })
        $repDisabled = @($repRules | Where-Object { ([string]$_.Status) -ne 'Enabled' })
    }

    # Lifecycle rules that expire noncurrent versions shorten the window in which a deleted or
    # overwritten object can still be recovered.
    $shortLifecycle = @()
    if ($lp.State -eq 'Ok' -and $lp.Value) {
        foreach ($lr in @((Get-ProtInner $lp.Value 'Configuration').Rules)) {
            if (([string]$lr.Status) -ne 'Enabled') { continue }
            $nc = $null
            if ($lr.NoncurrentVersionExpiration -and $lr.NoncurrentVersionExpiration.NoncurrentDays) { $nc = [int]$lr.NoncurrentVersionExpiration.NoncurrentDays }
            elseif ($lr.PSObject.Properties['NoncurrentVersionExpirationInDays'] -and $lr.NoncurrentVersionExpirationInDays) { $nc = [int]$lr.NoncurrentVersionExpirationInDays }
            if ($nc -and $nc -lt $script:ProtCfg.MinRetentionDays) { $shortLifecycle += [ordered]@{ ruleId = [string]$lr.Id; noncurrentDays = $nc } }
        }
    }

    $pab = $null
    if ($pp.State -eq 'Ok' -and $pp.Value) { $pab = Get-ProtInner $pp.Value 'PublicAccessBlockConfiguration' }
    $pabFull = [bool]($pab -and $pab.BlockPublicAcls -and $pab.IgnorePublicAcls -and $pab.BlockPublicPolicy -and $pab.RestrictPublicBuckets)

    $encEnabled = $false; $encAlgorithm = $null; $encKmsKey = $null; $encBucketKey = $false
    if ($ep.State -eq 'Ok' -and $ep.Value) {
        $encCfg = Get-ProtInner $ep.Value 'ServerSideEncryptionConfiguration'
        $encRules = if ($encCfg -and $encCfg.PSObject.Properties['ServerSideEncryptionRules']) { $encCfg.ServerSideEncryptionRules } else { $encCfg.Rules }
        $encRule = @($encRules) | Select-Object -First 1
        $apply = if ($encRule) { $encRule.ServerSideEncryptionByDefault } else { $null }
        if ($apply -and $apply.ServerSideEncryptionAlgorithm) {
            $encEnabled = $true
            $encAlgorithm = [string]$apply.ServerSideEncryptionAlgorithm
            $encKmsKey = [string]$apply.ServerSideEncryptionKeyManagementServiceKeyId
        }
        if ($encRule -and $null -ne $encRule.BucketKeyEnabled) { $encBucketKey = [bool]$encRule.BucketKeyEnabled }
    }

    $tagMap = @{}
    if ($tp.State -eq 'Ok' -and $tp.Value) {
        $tagSet = if ($tp.Value.PSObject.Properties['TagSet']) { $tp.Value.TagSet } else { $tp.Value }
        $tagMap = ConvertTo-ProtTagMap $tagSet
    }

    return [PSCustomObject]@{
        VersioningStatus              = $vStatus
        MfaDelete                     = $mfaDelete
        ObjectLockEnabled             = $lockEnabled
        ObjectLockMode                = $lockMode
        ObjectLockRetentionDays       = $lockDays
        ReplicationRuleCount          = $repRules.Count
        ReplicationEnabled            = $repEnabled
        ReplicationDisabled           = $repDisabled
        ReplicationDestinations       = @($repRules | ForEach-Object { if ($_.Destination) { [string]$_.Destination.BucketArn } })
        ShortLifecycleRules           = $shortLifecycle
        PublicAccessBlock             = $pab
        PublicAccessBlockFullyEnabled = $pabFull
        PublicAccessBlockReadable     = ($pp.State -in @('Ok','Absent'))
        EncryptionEnabled             = $encEnabled
        EncryptionAlgorithm           = $encAlgorithm
        EncryptionKmsKeyId            = $encKmsKey
        EncryptionBucketKeyEnabled    = $encBucketKey
        EncryptionReadable            = ($ep.State -in @('Ok','Absent'))
        TagsReadable                  = ($tp.State -eq 'Ok')
        Tags                          = $tagMap
        Limitations                   = @($limitations)
        EvidenceIncomplete            = $incomplete
    }
}

function Get-S3BucketProtection {
    param([string]$BucketName, [string]$Region, $Credential, $AccountInfo, [string]$AccountAlias, [double]$SizeBytes, [double]$ObjectCount)
    $acct = [string]$AccountInfo.Account
    $arn = "arn:$(Get-ProtArnPartition):s3:::$BucketName"
    $rec = New-ProtectionRecord -Service 'S3' -ResourceType 'S3 Bucket' -AccountInfo $AccountInfo -AccountAlias $AccountAlias -Region $Region `
        -ResourceId $BucketName -ResourceArn $arn -ResourceName $BucketName -SizeBytes $SizeBytes -SizeSource 'CloudWatchBucketSizeBytes'
    try {
        # Step 1: AWS Backup coverage for this account and region, collected once and reused.
        $ctx = Get-ProtectionContext -Credential $Credential -Region $Region -AccountInfo $AccountInfo
        Initialize-BackupContext -Ctx $ctx -Credential $Credential
        if (-not $ctx.BackupAvailable) {
            $rec.EvidenceIncomplete = $true
            [void]$rec.Limitations.Add('AWS Backup coverage could not be read (module missing, access denied or error).')
        }

        # Step 2: bucket configuration.
        $cfg = Read-S3BucketConfiguration -BucketName $BucketName -Region $Region -Credential $Credential -AccountId $acct
        foreach ($limitation in $cfg.Limitations) { [void]$rec.Limitations.Add($limitation) }
        if ($cfg.EvidenceIncomplete) { $rec.EvidenceIncomplete = $true }

        $bucketToolMatch = Get-ToolSignatureMatch -Tags $cfg.Tags -Text $BucketName
        $bucketToolNamespace = Get-CandidateToolNamespace -Tags $cfg.Tags
        $bak = if ($ctx.BackupProtected.ContainsKey($arn)) { $ctx.BackupProtected[$arn] } else { $null }

        # Step 3: identify what holds a recoverable copy of this bucket's objects.
        if ($cfg.VersioningStatus -eq 'Enabled') {
            Add-Mechanism $rec (New-Mechanism -Tool 'AWS native (S3)' -Method 'Versioning' -Confidence 'High' -Basis 'config' -Evidence "versioning status = $($cfg.VersioningStatus)" -PolicyDriven $true)
        }
        if ($cfg.ObjectLockEnabled) {
            $lockMethod = if ($cfg.ObjectLockMode) { "Object Lock ($($cfg.ObjectLockMode))" } else { 'Object Lock' }
            Add-Mechanism $rec (New-Mechanism -Tool 'AWS native (S3)' -Method $lockMethod -Confidence 'High' -Basis 'config' -Evidence "Object Lock enabled$(if ($cfg.ObjectLockRetentionDays) { ", default retention $($cfg.ObjectLockRetentionDays) day(s)" })" -PolicyDriven $true)
        }
        if ($cfg.ReplicationEnabled.Count -gt 0) {
            Add-Mechanism $rec (New-Mechanism -Tool 'AWS native (S3)' -Method 'Replication' -Confidence 'High' -Basis 'config' -Evidence "$($cfg.ReplicationEnabled.Count) enabled replication rule(s)" -PolicyDriven $true)
        }
        if ($bak) {
            Add-Mechanism $rec (New-Mechanism -Tool 'AWS Backup' -Method 'AWS Backup recovery point' -Confidence 'High' -Basis 'aws-api' -Evidence 'AWS Backup protected resource' -PolicyDriven $true)
            $rec.LastBackupUtc = $bak.LastBackupTime
        }
        if ($cfg.ObjectLockRetentionDays) { $rec.RetentionDays = $cfg.ObjectLockRetentionDays }

        # A backup product named on the bucket itself means either that it manages the bucket's
        # contents or that the bucket is that product's backup target. Reported as inferred.
        if ($bucketToolMatch) {
            Add-Mechanism $rec (New-Mechanism -Tool $bucketToolMatch.Tool -Method 'Bucket managed or targeted by backup tool' `
                -Confidence $bucketToolMatch.Confidence -Basis $bucketToolMatch.Basis -Evidence $bucketToolMatch.Evidence -PolicyDriven $true)
        }
        elseif ($bucketToolNamespace) {
            Add-Mechanism $rec (New-Mechanism -Tool "Unknown tool (tag namespace '$bucketToolNamespace')" -Method 'Bucket managed or targeted by backup tool' `
                -Confidence 'Low' -Basis 'tag-namespace' -Evidence "non-AWS tag namespace '$bucketToolNamespace' on the bucket" -PolicyDriven $true)
        }

        # Step 4: record the evidence behind the conclusion.
        $rec.Evidence['versioningStatus'] = $cfg.VersioningStatus
        $rec.Evidence['mfaDelete'] = $cfg.MfaDelete
        $rec.Evidence['objectLock'] = [ordered]@{ enabled = $cfg.ObjectLockEnabled; defaultMode = $cfg.ObjectLockMode; defaultRetentionDays = $cfg.ObjectLockRetentionDays }
        $rec.Evidence['replication'] = [ordered]@{
            enabledRules = $cfg.ReplicationEnabled.Count; disabledRules = $cfg.ReplicationDisabled.Count
            destinations = $cfg.ReplicationDestinations
        }
        $rec.Evidence['lifecycleRulesShorteningVersionRetention'] = $cfg.ShortLifecycleRules
        $rec.Evidence['publicAccessBlock'] = [ordered]@{ configuredAtBucketLevel = [bool]$cfg.PublicAccessBlock; fullyEnabled = $cfg.PublicAccessBlockFullyEnabled; note = 'Account-level Block Public Access is not evaluated.' }
        $rec.Evidence['defaultEncryption'] = [ordered]@{ enabled = $cfg.EncryptionEnabled; algorithm = $cfg.EncryptionAlgorithm; kmsKeyId = $cfg.EncryptionKmsKeyId; bucketKeyEnabled = $cfg.EncryptionBucketKeyEnabled }
        $rec.Evidence['bucketTags'] = [ordered]@{
            readable = $cfg.TagsReadable
            tagCount = $cfg.Tags.Count
            toolMatch = $(if ($bucketToolMatch) { [ordered]@{ tool = $bucketToolMatch.Tool; basis = $bucketToolMatch.Basis; evidence = $bucketToolMatch.Evidence } } else { $null })
            candidateNamespace = $bucketToolNamespace
        }
        $rec.Evidence['awsBackupLastBackupUtc'] = if ($bak) { Format-ProtIso $bak.LastBackupTime } else { $null }
        $rec.Evidence['objectCount'] = $ObjectCount

        # Step 5: evaluate the rules.
        $hasData = ($SizeBytes -gt 0) -or ($ObjectCount -gt 0)
        if ($rec.ProtectedBy.Count -eq 0 -and -not $rec.EvidenceIncomplete) {
            $sev = if ($hasData) { 'High' } else { 'Low' }
            Add-ProtectionFinding -Record $rec -RuleId 'AWS-S3-001' -Severity $sev `
                -Detail ("Versioning is '{0}', Object Lock is {1}, replication is {2} and the bucket is not in AWS Backup.{3}" -f $cfg.VersioningStatus, $(if ($cfg.ObjectLockEnabled) { 'on' } else { 'off' }), $(if ($cfg.ReplicationEnabled.Count -gt 0) { 'active' } else { 'not active' }), $(if ($hasData) { '' } else { ' The bucket reports no data.' })) `
                -Evidence ([ordered]@{ versioningStatus = $cfg.VersioningStatus; objectLockEnabled = $cfg.ObjectLockEnabled; replicationEnabledRules = $cfg.ReplicationEnabled.Count; inAwsBackup = $false })
        }
        if ($cfg.VersioningStatus -eq 'Suspended' -and $rec.ProtectedBy.Count -gt 0) {
            Add-ProtectionFinding -Record $rec -RuleId 'AWS-S3-002' -Detail 'Versioning is suspended; new overwrites and deletes are not versioned.' -Evidence ([ordered]@{ versioningStatus = $cfg.VersioningStatus })
        }
        if ($rec.ProtectedBy.Count -eq 1 -and $rec.ProtectedBy[0].method -eq 'Versioning') {
            Add-ProtectionFinding -Record $rec -RuleId 'AWS-S3-003' -Detail 'Versioning is the only protection: no Object Lock, no active replication and no AWS Backup copy.' -Evidence ([ordered]@{ mfaDelete = $cfg.MfaDelete })
        }
        if ($cfg.VersioningStatus -eq 'Enabled' -and $cfg.ShortLifecycleRules.Count -gt 0) {
            Add-ProtectionFinding -Record $rec -RuleId 'AWS-S3-004' -Detail ("{0} lifecycle rule(s) expire noncurrent versions in fewer than {1} days." -f $cfg.ShortLifecycleRules.Count, $script:ProtCfg.MinRetentionDays) -Evidence ([ordered]@{ rules = $cfg.ShortLifecycleRules; minimumDays = $script:ProtCfg.MinRetentionDays })
        }
        if ($cfg.ReplicationRuleCount -gt 0 -and $cfg.ReplicationEnabled.Count -eq 0) {
            Add-ProtectionFinding -Record $rec -RuleId 'AWS-S3-005' -Detail "$($cfg.ReplicationDisabled.Count) replication rule(s) exist but none are enabled." -Evidence ([ordered]@{ disabledRules = $cfg.ReplicationDisabled.Count })
        }
        if ($cfg.PublicAccessBlockReadable -and -not $cfg.PublicAccessBlockFullyEnabled) {
            Add-ProtectionFinding -Record $rec -RuleId 'AWS-S3-006' -Detail 'Not all four bucket-level Block Public Access settings are enabled.' -Evidence ([ordered]@{ configuredAtBucketLevel = [bool]$cfg.PublicAccessBlock })
        }
        if ($cfg.EncryptionReadable -and -not $cfg.EncryptionEnabled) {
            Add-ProtectionFinding -Record $rec -RuleId 'AWS-S3-007' -Detail 'No default server-side encryption is configured on the bucket.' -Evidence ([ordered]@{ defaultEncryptionEnabled = $false })
        }
        Add-BackupJobFindings -Record $rec -Ctx $ctx -Arns @($arn)
    }
    catch {
        $rec.Status = 'NotAssessed'
        $rec.NotAssessedReason = "Protection assessment failed: $($_.Exception.Message)"
    }
    return (Complete-ProtectionRecord $rec)
}

# ---------------------------------------------------------------------------
# Findings about the backup estate itself, at account and region level
# ---------------------------------------------------------------------------
function Get-InfraFindings {
    $out = [System.Collections.ArrayList]::new()
    $add = {
        param($Ctx, [string]$RuleId, [string]$Service, [string]$ResourceType, [string]$ResourceId, [string]$Detail, $Evidence, [string]$Severity)
        $rule = $script:RuleCatalog[$RuleId]
        [void]$out.Add([ordered]@{
            accountId = $Ctx.AccountId; region = $Ctx.Region; service = $Service; resourceType = $ResourceType; resourceId = $ResourceId
            ruleId = $RuleId; severity = $(if ($Severity) { $Severity } else { $rule.defaultSeverity })
            title = $rule.title; detail = $Detail; remediation = $rule.remediation; evidence = $Evidence
        })
    }
    foreach ($ctx in $script:ProtectionContext.Values) {
        if ($ctx.BackupAvailable) {
            foreach ($v in $ctx.BackupVaults) {
                if (-not $v.locked -and $v.recoveryPoints -gt 0) {
                    & $add $ctx 'AWS-BKP-001' 'AWSBackup' 'BackupVault' $v.vaultName ("Vault '{0}' holds {1} recovery point(s) and has no Vault Lock." -f $v.vaultName, $v.recoveryPoints) ([ordered]@{ recoveryPoints = $v.recoveryPoints; locked = $false })
                }
            }
            foreach ($pl in $ctx.BackupPlans) {
                $noCopy = @($pl.rules | Where-Object { @($_.copyDestinations).Count -eq 0 } | ForEach-Object { $_.ruleName })
                if ($noCopy.Count -gt 0) {
                    & $add $ctx 'AWS-BKP-002' 'AWSBackup' 'BackupPlan' $pl.planName ("Plan '{0}' has {1} rule(s) with no copy action: {2}." -f $pl.planName, $noCopy.Count, ($noCopy -join ', ')) ([ordered]@{ rulesWithoutCopy = $noCopy })
                }
            }
            if ($ctx.BackupJobProblemTotal -gt 0) {
                & $add $ctx 'AWS-BKP-004' 'AWSBackup' 'BackupJobs' 'last-30-days' ("{0} of {1} AWS Backup jobs in the last 30 days failed, expired, aborted or completed partially." -f $ctx.BackupJobProblemTotal, $ctx.BackupJobTotal) ([ordered]@{ jobsByState = $ctx.BackupJobStates })
            }
            if ($ctx.BackupPlans.Count -gt 0) {
                $notOptedIn = @('EBS','EC2','RDS','Aurora','S3' | Where-Object { $ctx.BackupOptIn.ContainsKey($_) -and -not $ctx.BackupOptIn[$_] })
                if ($notOptedIn.Count -gt 0) {
                    & $add $ctx 'AWS-BKP-005' 'AWSBackup' 'RegionSettings' $ctx.Region ("Backup plans exist but these resource types are not opted in: {0}." -f ($notOptedIn -join ', ')) ([ordered]@{ notOptedIn = $notOptedIn })
                }
            }
        }
        if ($ctx.DlmAvailable) {
            foreach ($p in $ctx.DlmPolicies) {
                if ($p.state -ne 'ENABLED') {
                    & $add $ctx 'AWS-DLM-001' 'DLM' 'LifecyclePolicy' $p.policyId ("DLM policy '{0}' state is {1}. {2}" -f $p.policyId, $p.state, $p.statusMessage) ([ordered]@{ state = $p.state; statusMessage = $p.statusMessage })
                }
            }
        }
    }
    return @($out)
}

# ---------------------------------------------------------------------------
# Reporting
# ---------------------------------------------------------------------------
function ConvertTo-InventoryMap {
    param($Object)
    $m = [ordered]@{}
    foreach ($p in $Object.PSObject.Properties) {
        if ($script:ProtectionColumns -contains $p.Name) { continue }
        $v = $p.Value
        if ($p.Name -eq 'AwsAccountId') { $v = ([string]$v) -replace [char]0x200B, '' }
        elseif ($v -is [datetime]) { $v = Format-ProtIso $v }
        elseif ($null -ne $v -and $v -isnot [string] -and $v -isnot [ValueType]) { $v = [string]$v }
        $m[$p.Name] = $v
    }
    return $m
}

function Get-UnifiedRecords {
    param([string]$AccountId)
    $list = [System.Collections.ArrayList]::new()
    $accounts = if ($AccountId) { @($AccountId) } else { @($script:ServiceDataByAccount.Keys) }
    $sizeProps = @('SizeGiB','StorageCapacityGiB','TotalSizeGiB','TableSizeGiB','VolumesSizeGiB')
    foreach ($acct in $accounts) {
        if (-not $script:ServiceDataByAccount.ContainsKey($acct)) { continue }
        $alias = ($script:AccountsProcessed | Where-Object { $_.Account -eq $acct } | Select-Object -First 1).AccountAlias
        foreach ($svc in @($script:ServiceDataByAccount[$acct].Keys)) {
            $cfg = $script:ServiceRegistry[$svc]
            foreach ($obj in @($script:ServiceDataByAccount[$acct][$svc])) {
                if (-not $obj) { continue }
                $idVal = $obj.($cfg.IdProperty)
                if (-not $idVal -and $obj.PSObject.Properties['ClusterName']) { $idVal = $obj.ClusterName }
                $id = [string]$idVal
                $region = [string]$obj.Region
                $rec = $script:ProtectionStore["$svc|$acct|$region|$id"]
                if ($rec) {
                    [void]$list.Add([PSCustomObject]@{
                        AccountId = $acct; AccountAlias = $rec.AccountAlias; Region = $region; Service = $svc; ResourceType = $rec.ResourceType
                        ResourceId = $id; ResourceName = $rec.ResourceName; ResourceArn = $rec.ResourceArn; GroupId = $rec.GroupId
                        SizeBytes = $rec.SizeBytes; SizeSource = $rec.SizeSource; Status = $rec.Status; Reason = $rec.NotAssessedReason
                        Record = $rec; Inventory = $obj
                    })
                } else {
                    $gib = $null
                    foreach ($sp in $sizeProps) { if ($obj.PSObject.Properties[$sp] -and $null -ne $obj.$sp) { $gib = [double]$obj.$sp; break } }
                    $reason = "Protection assessment for $svc is not included in this release."
                    [void]$list.Add([PSCustomObject]@{
                        AccountId = $acct; AccountAlias = $alias; Region = $region; Service = $svc; ResourceType = $svc
                        ResourceId = $id; ResourceName = $id; ResourceArn = $null; GroupId = "$svc|$region|$id"
                        SizeBytes = $(if ($null -ne $gib) { $gib * 1GB } else { 0.0 }); SizeSource = 'Inventory'; Status = 'NotAssessed'; Reason = $reason
                        Record = $null; Inventory = $obj
                    })
                }
            }
        }
    }
    return @($list)
}

function Measure-ProtectionRecords {
    param($Records)
    $m = [ordered]@{
        Resources = 0; Protected = 0; AtRisk = 0; Unprotected = 0; NotAssessed = 0; NotApplicable = 0
        BytesProtected = 0.0; BytesAtRisk = 0.0; BytesUnprotected = 0.0; BytesNotAssessed = 0.0
    }
    $seen = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($r in @($Records)) {
        if (-not $seen.Add("$($r.AccountId)|$($r.GroupId)")) { continue }
        $m.Resources++
        $m[$r.Status]++
        switch ($r.Status) {
            'Protected'   { $m.BytesProtected += $r.SizeBytes }
            'AtRisk'      { $m.BytesAtRisk += $r.SizeBytes }
            'Unprotected' { $m.BytesUnprotected += $r.SizeBytes }
            'NotAssessed' { $m.BytesNotAssessed += $r.SizeBytes }
        }
    }
    return $m
}

function Get-RiskFindingRows {
    param([string]$AccountId)
    $rows = [System.Collections.ArrayList]::new()
    foreach ($r in @(Get-UnifiedRecords -AccountId $AccountId)) {
        if (-not $r.Record) { continue }
        foreach ($f in $r.Record.Findings) {
            [void]$rows.Add([PSCustomObject]@{
                Severity = $f.severity; AwsAccountId = $r.AccountId; Region = $r.Region; Service = $r.Service; ResourceType = $r.ResourceType
                ResourceId = $r.ResourceId; RuleId = $f.ruleId; Finding = $f.title; Detail = $f.detail; Remediation = $f.remediation; ProtectionStatus = $r.Status
            })
        }
    }
    foreach ($f in @(Get-InfraFindings)) {
        if ($AccountId -and $f.accountId -ne $AccountId) { continue }
        [void]$rows.Add([PSCustomObject]@{
            Severity = $f.severity; AwsAccountId = $f.accountId; Region = $f.region; Service = $f.service; ResourceType = $f.resourceType
            ResourceId = $f.resourceId; RuleId = $f.ruleId; Finding = $f.title; Detail = $f.detail; Remediation = $f.remediation; ProtectionStatus = ''
        })
    }
    return @($rows | Sort-Object -Property @{ Expression = { $script:SeverityRank[$_.Severity] }; Descending = $true }, Service, ResourceId)
}

function Get-ProtectionSummaryRows {
    param([string]$AccountId)
    $recs = @(Get-UnifiedRecords -AccountId $AccountId)
    if ($recs.Count -eq 0) { return @() }
    $scope = if ($AccountId) { $AccountId } else { 'All accounts' }
    $rows = [System.Collections.ArrayList]::new()
    $toRow = {
        param([string]$Label, $M)
        $assessedBytes = $M.BytesProtected + $M.BytesAtRisk + $M.BytesUnprotected
        [PSCustomObject][ordered]@{
            Scope = $scope; Service = $Label; Resources = $M.Resources
            Protected = $M.Protected; AtRisk = $M.AtRisk; Unprotected = $M.Unprotected; NotAssessed = $M.NotAssessed; NotApplicable = $M.NotApplicable
            'Unprotected Size (GiB)' = [math]::Round($M.BytesUnprotected / 1GB, 2)
            'At Risk Size (GiB)' = [math]::Round($M.BytesAtRisk / 1GB, 2)
            'Protected Size (GiB)' = [math]::Round($M.BytesProtected / 1GB, 2)
            'Unprotected % of Assessed Size' = $(if ($assessedBytes -gt 0) { [math]::Round(100 * $M.BytesUnprotected / $assessedBytes, 1) } else { 0 })
        }
    }
    foreach ($g in ($recs | Group-Object -Property Service | Sort-Object Name)) {
        [void]$rows.Add((& $toRow $g.Name (Measure-ProtectionRecords -Records $g.Group)))
    }
    [void]$rows.Add((& $toRow 'TOTAL' (Measure-ProtectionRecords -Records $recs)))
    return @($rows)
}

function Get-RuleReferenceRows {
    param([string]$AccountId)
    $counts = @{}
    foreach ($f in @(Get-RiskFindingRows -AccountId $AccountId)) {
        $id = [string]$f.RuleId
        if (-not $counts.ContainsKey($id)) { $counts[$id] = 0 }
        $counts[$id]++
    }
    $rows = [System.Collections.ArrayList]::new()
    foreach ($rule in $script:RuleCatalog.Values) {
        [void]$rows.Add([PSCustomObject][ordered]@{
            RuleId                       = $rule.ruleId
            Severity                     = $rule.defaultSeverity
            'Sets AtRisk'                = $(if ($script:SeverityRank[[string]$rule.defaultSeverity] -ge 3) { 'Yes' } else { 'No' })
            Service                      = $rule.service
            Finding                      = $rule.title
            'Why It Matters'             = $rule.whyItMatters
            Remediation                  = $rule.remediation
            'Occurrences In This Report' = $(if ($counts.ContainsKey([string]$rule.ruleId)) { $counts[[string]$rule.ruleId] } else { 0 })
        })
    }
    return @($rows | Sort-Object -Property RuleId)
}

function Get-ProtectionGlossaryRows {
    $rows = [System.Collections.ArrayList]::new()
    $add = {
        param([string]$Section, [string]$Term, [string]$Meaning)
        [void]$rows.Add([PSCustomObject][ordered]@{ Section = $Section; Term = $Term; Meaning = $Meaning })
    }

    & $add 'Protection Status' 'Protected'     'At least one recoverable-copy mechanism was detected and no High or Critical finding applies.'
    & $add 'Protection Status' 'AtRisk'        'A protection mechanism exists, but at least one High or Critical finding applies - for example stale backups, only some attached volumes covered, or retention disabled.'
    & $add 'Protection Status' 'Unprotected'   'No backup, snapshot, point-in-time recovery, versioning, replication or AWS Backup coverage was detected, and every evidence source was read successfully.'
    & $add 'Protection Status' 'NotAssessed'   'Protection could not be determined: a permission was denied, a module was missing, an API failed, or this service is not yet assessed. Never counted as Unprotected, so a collection gap is not mistaken for missing backup.'
    & $add 'Protection Status' 'NotApplicable' 'There is nothing to protect, for example an EC2 instance with only instance-store storage.'
    & $add 'Protection Status' 'How status is decided' 'No mechanism + incomplete evidence = NotAssessed. No mechanism + complete evidence = Unprotected. Mechanism + High or Critical finding = AtRisk. Otherwise Protected.'

    & $add 'Severity' 'Critical' 'Counts toward AtRisk. Data loss is occurring or certain without intervention.'
    & $add 'Severity' 'High'     'Counts toward AtRisk. Recovery would fail or lose significant data.'
    & $add 'Severity' 'Medium'   'Reported but does NOT change status. Protection works but falls short of good practice.'
    & $add 'Severity' 'Low'      'Reported but does NOT change status. Hardening or hygiene observation.'
    & $add 'Severity' 'Info'     'Contextual only.'
    & $add 'Severity' 'Why a resource can be Protected with findings' 'Only High and Critical findings move a resource to AtRisk. A Protected resource may still carry Medium and Low findings worth fixing.'

    & $add 'Detection Basis' 'aws-api'       'AWS itself reported the mechanism, for example an AWS Backup recovery point. This is fact, not inference.'
    & $add 'Detection Basis' 'config'        'Read directly from the resource configuration, for example RDS backup retention or S3 versioning. This is fact, not inference.'
    & $add 'Detection Basis' 'tag-namespace' 'A backup product name appeared as the namespace of a tag key, for example "commvault:vendor". Strong inference - products write these tags themselves.'
    & $add 'Detection Basis' 'tag-key'       'A backup product name appeared inside a tag key. Strong inference.'
    & $add 'Detection Basis' 'tag-value'     'A backup product name appeared in a tag value. Moderate inference - values are more often typed by people.'
    & $add 'Detection Basis' 'description'   'A product name or marker appeared in a snapshot description, name or identifier. Moderate inference.'
    & $add 'Detection Basis' 'cadence'       'No product was named, but snapshots arrive on a consistent schedule, which proves automation exists without identifying it. Used only when no policy-driven mechanism was already found.'
    & $add 'Detection Basis' 'none'          'A copy exists but nothing indicates what created it. Reported as Unattributed.'

    & $add 'Confidence' 'High'   'Reported by an AWS API or read from configuration, or a product namespace tag was matched.'
    & $add 'Confidence' 'Medium' 'Inferred from a name, value, description or snapshot cadence.'
    & $add 'Confidence' 'Low'    'Weak or indirect signal only.'

    & $add 'Important Notes' 'Backup tool identity is always an inference' 'AWS exposes no field naming the product that created a snapshot. Tool names come from tags, identifiers, descriptions and cadence written by that product. Entries marked inferred are indications, not confirmation.'
    & $add 'Important Notes' 'Missing evidence is never reported as Unprotected' 'If an evidence source could not be read, affected resources become NotAssessed and the cause is recorded as a collection gap.'
    & $add 'Important Notes' 'Aurora clusters are counted once' 'Aurora cluster members share one protection group so shared cluster storage is not counted once per instance.'
    & $add 'Important Notes' 'Services assessed' ('Protection is assessed for: {0}. Other inventoried services are reported as NotAssessed.' -f ($script:ProtAssessedServices -join ', '))
    & $add 'Important Notes' 'Thresholds used in this run' ('Backup considered fresh within {0} hours; stale beyond {1} days; minimum acceptable retention {2} days. Override with -BackupFreshHours, -BackupStaleDays and -MinRetentionDays.' -f $script:ProtCfg.FreshHours, $script:ProtCfg.StaleDays, $script:ProtCfg.MinRetentionDays)
    & $add 'Important Notes' 'Where to find full detail' 'The JSON report contains per-resource evidence, the complete rule catalogue, collection gaps and backup infrastructure detail. Run with -OutputFormat Both or Json.'

    return @($rows)
}

function Export-ProtectionJson {
    param([string]$Path)
    try {
        $recs = @(Get-UnifiedRecords)
        $risk = @(Get-RiskFindingRows)
        $totals = Measure-ProtectionRecords -Records $recs
        $assessedBytes = $totals.BytesProtected + $totals.BytesAtRisk + $totals.BytesUnprotected

        $resources = [System.Collections.ArrayList]::new()
        foreach ($r in $recs) {
            $p = $r.Record
            $protection = if ($p) {
                [ordered]@{
                    status = $p.Status; assessmentConfidence = $p.Confidence; notAssessedReason = $p.NotAssessedReason
                    protectedBy = @($p.ProtectedBy); lastBackupUtc = (Format-ProtIso $p.LastBackupUtc); backupAgeHours = (Get-ProtAgeHours $p.LastBackupUtc)
                    retentionDays = $p.RetentionDays; limitations = @($p.Limitations); evidence = $p.Evidence; findings = @($p.Findings)
                }
            } else {
                [ordered]@{
                    status = $r.Status; assessmentConfidence = 'None'; notAssessedReason = $r.Reason
                    protectedBy = @(); lastBackupUtc = $null; backupAgeHours = $null; retentionDays = $null
                    limitations = @(); evidence = [ordered]@{}; findings = @()
                }
            }
            [void]$resources.Add([ordered]@{
                id = $r.ResourceId; name = $r.ResourceName; arn = $r.ResourceArn; service = $r.Service; resourceType = $r.ResourceType
                accountId = $r.AccountId; accountAlias = $r.AccountAlias; region = $r.Region; protectionGroupId = $r.GroupId
                size = [ordered]@{ bytes = [int64]$r.SizeBytes; gib = [math]::Round($r.SizeBytes / 1GB, 4); gb = [math]::Round($r.SizeBytes / 1e9, 4); source = $r.SizeSource }
                protection = $protection
                inventory = (ConvertTo-InventoryMap $r.Inventory)
            })
        }

        $byService = [ordered]@{}
        foreach ($g in ($recs | Group-Object -Property Service | Sort-Object Name)) { $byService[$g.Name] = Measure-ProtectionRecords -Records $g.Group }
        $byAccount = [ordered]@{}
        foreach ($g in ($recs | Group-Object -Property AccountId | Sort-Object Name)) { $byAccount[$g.Name] = Measure-ProtectionRecords -Records $g.Group }

        $sevCounts = [ordered]@{ Critical = 0; High = 0; Medium = 0; Low = 0; Info = 0 }
        foreach ($f in $risk) { $sevCounts[$f.Severity]++ }
        $ruleCounts = @($risk | Group-Object -Property RuleId | Sort-Object Count -Descending | ForEach-Object {
            $rule = $script:RuleCatalog[$_.Name]
            [ordered]@{ ruleId = $_.Name; severity = $rule.defaultSeverity; title = $rule.title; occurrences = $_.Count }
        })

        $toolRollup = @{}
        foreach ($r in $recs) {
            if (-not $r.Record) { continue }
            foreach ($m in $r.Record.ProtectedBy) {
                $key = [string]$m.tool
                if (-not $toolRollup.ContainsKey($key)) {
                    $toolRollup[$key] = [ordered]@{
                        tool = $key; resourceCount = 0; bytes = 0.0; services = @{}
                        bestConfidence = $m.confidence; inferred = [bool]$m.inferred; bases = @{}; exampleEvidence = [string]$m.evidence
                    }
                }
                $t = $toolRollup[$key]
                $t.resourceCount++
                $t.bytes += $r.SizeBytes
                $t.services[$r.Service] = $true
                $t.bases[[string]$m.basis] = $true
                if (-not $m.inferred) { $t.inferred = $false }
                if ($script:ConfidenceRank[[string]$m.confidence] -gt $script:ConfidenceRank[[string]$t.bestConfidence]) { $t.bestConfidence = $m.confidence }
            }
        }
        $toolsDetected = @($toolRollup.Values | Sort-Object -Property @{ Expression = { $_.resourceCount }; Descending = $true } | ForEach-Object {
            [ordered]@{
                tool = $_.tool; resourceCount = $_.resourceCount
                sizeGiB = [math]::Round($_.bytes / 1GB, 2)
                services = @($_.services.Keys | Sort-Object)
                detectionBases = @($_.bases.Keys | Sort-Object)
                confidence = $_.bestConfidence
                inferred = $_.inferred
                exampleEvidence = $_.exampleEvidence
            }
        })

        # Snapshot cadence is computed for every volume, but only becomes a mechanism when no tool was
        # named. Surface it separately so scheduled automation is visible even where a tool is known.
        $cadenceVolumes = 0; $cadenceScheduled = 0; $cadenceResources = 0
        $cadenceByLabel = @{}
        foreach ($r in $recs) {
            if (-not $r.Record) { continue }
            $hit = $false
            foreach ($v in @($r.Record.Evidence['volumeCoverage'])) {
                if (-not $v -or -not $v.snapshotCadence) { continue }
                $cadenceVolumes++
                if ($v.snapshotCadence.scheduled) {
                    $cadenceScheduled++; $hit = $true
                    $lbl = [string]$v.snapshotCadence.label
                    if (-not $cadenceByLabel.ContainsKey($lbl)) { $cadenceByLabel[$lbl] = 0 }
                    $cadenceByLabel[$lbl]++
                }
            }
            if ($hit) { $cadenceResources++ }
        }
        $snapshotCadenceSummary = [ordered]@{
            volumesWithCadenceComputed = $cadenceVolumes
            volumesOnAConsistentSchedule = $cadenceScheduled
            resourcesWithScheduledSnapshots = $cadenceResources
            byInterval = $cadenceByLabel
            note = 'A consistent snapshot interval demonstrates automation regardless of which tool produced it. Where a tool was already identified by tag, that tool is reported in toolsDetected and the cadence is corroborating evidence rather than a separate mechanism.'
        }

        $messages = [System.Collections.ArrayList]::new()
        $assessedCount = $totals.Protected + $totals.AtRisk + $totals.Unprotected
        [void]$messages.Add(("{0} protection groups inventoried; {1} assessed: {2} Protected, {3} AtRisk, {4} Unprotected. {5} NotAssessed, {6} NotApplicable." -f $totals.Resources, $assessedCount, $totals.Protected, $totals.AtRisk, $totals.Unprotected, $totals.NotAssessed, $totals.NotApplicable))
        if ($assessedBytes -gt 0) {
            [void]$messages.Add(("{0} GiB of assessed data ({1}%) has no detectable backup; a further {2} GiB is AtRisk." -f [math]::Round($totals.BytesUnprotected / 1GB, 1), [math]::Round(100 * $totals.BytesUnprotected / $assessedBytes, 1), [math]::Round($totals.BytesAtRisk / 1GB, 1)))
        }
        foreach ($svc in $byService.Keys) {
            $m = $byService[$svc]
            if ($m.Unprotected -gt 0) { [void]$messages.Add(("{0}: {1} of {2} are Unprotected ({3} GiB)." -f $svc, $m.Unprotected, $m.Resources, [math]::Round($m.BytesUnprotected / 1GB, 1))) }
            if ($m.AtRisk -gt 0) { [void]$messages.Add(("{0}: {1} of {2} are AtRisk." -f $svc, $m.AtRisk, $m.Resources)) }
        }
        if ($sevCounts.Critical + $sevCounts.High -gt 0) { [void]$messages.Add(("{0} Critical and {1} High severity findings; see findings and ruleCatalog." -f $sevCounts.Critical, $sevCounts.High)) }
        $namedTools = @($toolsDetected | Where-Object { $_.tool -notin @('AWS Backup','AWS DLM','AWS native (RDS)','AWS native (S3)','Unattributed','Unknown','AMI (image-based)') -and $_.tool -notlike 'Unknown*' })
        if ($namedTools.Count -gt 0) {
            [void]$messages.Add(("Third-party or non-AWS backup tooling inferred: {0}. These are inferences from tags, identifiers and descriptions, not confirmations." -f (($namedTools | ForEach-Object { "$($_.tool) ($($_.resourceCount) resources, $($_.confidence) confidence)" }) -join '; ')))
        }
        $unknownAutomation = @($toolsDetected | Where-Object { $_.tool -like 'Unknown tool*' })
        if ($unknownAutomation.Count -gt 0) {
            [void]$messages.Add(("Automation was detected on {0} resource(s) without identifying the tool; these are protected by something that is not an AWS-native service." -f (($unknownAutomation | Measure-Object -Property resourceCount -Sum).Sum)))
        }
        if ($snapshotCadenceSummary.volumesOnAConsistentSchedule -gt 0) {
            [void]$messages.Add(("{0} volume(s) across {1} resource(s) receive snapshots on a consistent schedule, which demonstrates working automation." -f $snapshotCadenceSummary.volumesOnAConsistentSchedule, $snapshotCadenceSummary.resourcesWithScheduledSnapshots))
        }
        $notImpl = @($recs | Where-Object { -not $_.Record } | ForEach-Object { $_.Service } | Sort-Object -Unique)
        if ($notImpl.Count -gt 0) { [void]$messages.Add(("Protection is not assessed for: {0}." -f ($notImpl -join ', '))) }
        if ($script:CollectionGaps.Count -gt 0) { [void]$messages.Add(("{0} data collection gap(s) were recorded; affected resources are reported as NotAssessed or with reduced confidence (see collectionGaps)." -f $script:CollectionGaps.Count)) }

        $backupInfra = [System.Collections.ArrayList]::new()
        $srcState = {
            param([bool]$Attempted, [bool]$Readable)
            if (-not $Attempted) { return 'not-attempted' }
            if ($Readable) { return 'ok' }
            return 'unavailable'
        }
        foreach ($ctx in ($script:ProtectionContext.Values | Sort-Object { $_.AccountId }, { $_.Region })) {
            [void]$backupInfra.Add([ordered]@{
                accountId = $ctx.AccountId; region = $ctx.Region
                awsBackup = [ordered]@{
                    state = (& $srcState $ctx.BackupLoaded $ctx.BackupAvailable)
                    readable = $ctx.BackupAvailable; protectedResourceCount = $ctx.BackupProtected.Count
                    plans = $ctx.BackupPlans; vaults = $ctx.BackupVaults; resourceTypeOptIn = $ctx.BackupOptIn
                    jobsLast30Days = [ordered]@{ total = $ctx.BackupJobTotal; problemJobs = $ctx.BackupJobProblemTotal; byState = $ctx.BackupJobStates }
                }
                dlm = [ordered]@{ state = (& $srcState $ctx.DlmLoaded $ctx.DlmAvailable); readable = $ctx.DlmAvailable; policies = $ctx.DlmPolicies }
                ebsSnapshots = [ordered]@{ state = (& $srcState $ctx.SnapLoaded $ctx.SnapshotsAvailable); readable = $ctx.SnapshotsAvailable; count = $ctx.SnapshotStats.Count; totalSourceVolumeGiB = $ctx.SnapshotStats.TotalGiB; byOrigin = $ctx.SnapshotStats.ByOrigin }
                rds = [ordered]@{ state = (& $srcState $ctx.RdsLoaded (-not $ctx.RdsIncomplete)); snapshotCount = $ctx.RdsSnapshotCount; clusterCount = $ctx.RdsClusters.Count }
                note = 'state=not-attempted means no assessed resource in this account/region required that source (for example EBS snapshots are only read when EC2 or volume services are inventoried). It does not indicate a failure.'
            })
        }

        $report = [ordered]@{
            schemaVersion = '1.0'
            generatedAtUtc = (Format-ProtIso (Get-Date))
            about = 'AWS data inventory and data protection posture report produced by CVAWSCloudSizingScript with the CVAWSProtectionAssessment module. Each entry in resources[] is one inventoried AWS resource with its size, how (and whether) its data is protected, the evidence behind that conclusion, and risk findings. Status values: Protected = at least one recoverable-copy mechanism and no High/Critical finding; AtRisk = protected but with High/Critical findings; Unprotected = no mechanism detected; NotAssessed = insufficient evidence (see notAssessedReason and collectionGaps); NotApplicable = nothing to protect. Aurora cluster members share one protectionGroupId and their shared storage is counted once. Backup tool identity is inferred from tags, identifiers, descriptions and snapshot cadence; entries with inferred=true are not confirmations.'
            tool = [ordered]@{
                name = 'CVAWSCloudSizingScript + CVAWSProtectionAssessment'
                addOnVersion = $script:ProtScriptVersion
                assessedServices = $script:ProtAssessedServices
                toolSignatures = [ordered]@{ builtIn = @($script:BuiltInToolSignatures).Count; custom = $script:CustomSignatureCount; signatureFile = $script:ProtCfg.SignatureFile }
            }
            parameters = [ordered]@{
                regions = $script:ProtCfg.Regions
                services = @($script:EnabledServices.Keys | Where-Object { $script:EnabledServices[$_] })
                thresholds = [ordered]@{ backupFreshHours = $script:ProtCfg.FreshHours; backupStaleDays = $script:ProtCfg.StaleDays; minRetentionDays = $script:ProtCfg.MinRetentionDays }
            }
            summary = [ordered]@{
                keyMessages = @($messages)
                totals = $totals
                assessedBytes = [int64]$assessedBytes
                findingsBySeverity = $sevCounts
                findingsByRule = $ruleCounts
                toolsDetected = $toolsDetected
                snapshotCadence = $snapshotCadenceSummary
                byService = $byService
                byAccount = $byAccount
            }
            accounts = @($script:AccountsProcessed | ForEach-Object { [ordered]@{ accountId = $_.Account; alias = $_.AccountAlias } })
            resources = @($resources)
            findings = @($risk | ForEach-Object { [ordered]@{ severity = $_.Severity; accountId = $_.AwsAccountId; region = $_.Region; service = $_.Service; resourceType = $_.ResourceType; resourceId = $_.ResourceId; ruleId = $_.RuleId; title = $_.Finding; detail = $_.Detail } })
            backupInfrastructure = @($backupInfra)
            collectionGaps = @($script:CollectionGaps)
            ruleCatalog = @($script:RuleCatalog.Values)
            statusDefinitions = [ordered]@{
                Protected = 'A recoverable-copy mechanism exists and there is no High or Critical finding.'
                AtRisk = 'Protection exists but at least one High or Critical finding applies, for example stale backups, partial volume coverage or retention disabled.'
                Unprotected = 'No backup, snapshot, PITR, versioning, replication or AWS Backup coverage was detected.'
                NotAssessed = 'Insufficient evidence: permission denied, a missing module, an API error, or a service this release does not assess.'
                NotApplicable = 'Nothing to protect, for example an instance with only instance-store storage.'
            }
            fieldDictionary = [ordered]@{
                'size.source' = 'How the size was obtained: ProvisionedEBS, ProvisionedAllocatedStorage, AuroraClusterStorage, AuroraClusterSharedStorage (already counted on another cluster member), CloudWatchBucketSizeBytes, or Inventory for services this release does not assess.'
                'protection.protectedBy' = 'Mechanisms holding a recoverable copy. Each entry has: tool (AWS Backup, AWS DLM, AWS native, a named product, "Unknown tool (...)" where automation is detected but unnamed, or "Unattributed" for ad-hoc copies); method; confidence (High/Medium/Low); basis (aws-api, config, tag-namespace, tag-key, tag-value, description, cadence, none); evidence (the exact marker matched); policyDriven (true when the copy looks scheduled and retention-managed); inferred (true when the tool was deduced rather than reported by an AWS API).'
                'protection.evidence.volumeCoverage[].snapshotCadence' = 'Snapshot interval analysis per volume. scheduled=true means snapshots arrive on a consistent interval, which demonstrates automation even when no tool name was found.'
                'protection.lastBackupUtc' = 'Most recent recovery point. For multi-volume resources this is the oldest of the per-volume latest backups, so it reflects the weakest link.'
                'protection.assessmentConfidence' = 'High = all evidence sources read; Medium = some sources unavailable but protection was proven; None = not assessed.'
                'protection.limitations' = 'Evidence sources that could not be read for this specific resource.'
                'summary.toolsDetected' = 'Every backup tool or mechanism seen across the estate, with the resource count and data volume it covers, and whether the attribution was inferred.'
                'summary.snapshotCadence' = 'How many volumes receive snapshots on a consistent interval. Scheduled cadence proves automation is running even where the tool is already identified by tag.'
                'protection.evidence.defaultEncryption' = 'S3 default bucket encryption (SSE-S3 or SSE-KMS). Objects written without explicit encryption headers inherit this setting.'
                'protection.evidence.bucketTags' = 'S3 bucket tag inspection used to identify a third-party tool that manages the bucket or uses it as a backup target.'
                'protection.evidence.crossRegionBackupReplication' = 'RDS cross-region automated backup replication, plus any AWS Backup plan copy actions that would place a copy outside the source region or account.'
                'inventory' = 'Raw inventory columns exactly as they appear in the Excel detail sheets; tags appear as Tag_<key>.'
            }
        }

        $report | ConvertTo-Json -Depth 20 | Out-File -FilePath $Path -Encoding utf8
        return $true
    }
    catch {
        Write-ScriptOutput "Failed to create JSON protection report: $_" -Level Error
        return $false
    }
}

function Write-ProtectionBanner {
    try {
        $recs = @(Get-UnifiedRecords)
        if ($recs.Count -eq 0) { return }
        $t = Measure-ProtectionRecords -Records $recs
        $assessedBytes = $t.BytesProtected + $t.BytesAtRisk + $t.BytesUnprotected
        Write-ScriptOutput "=== Data Protection Summary ===" -Level Success
        Write-ScriptOutput ("Protection groups: {0} | Protected: {1} | AtRisk: {2} | Unprotected: {3} | NotAssessed: {4} | NotApplicable: {5}" -f $t.Resources, $t.Protected, $t.AtRisk, $t.Unprotected, $t.NotAssessed, $t.NotApplicable) -Level Info
        if ($assessedBytes -gt 0) {
            $lvl = if ($t.BytesUnprotected -gt 0) { 'Warning' } else { 'Success' }
            Write-ScriptOutput ("Unprotected data: {0} GiB ({1}% of assessed) | AtRisk data: {2} GiB" -f [math]::Round($t.BytesUnprotected / 1GB, 1), [math]::Round(100 * $t.BytesUnprotected / $assessedBytes, 1), [math]::Round($t.BytesAtRisk / 1GB, 1)) -Level $lvl
        }
        $risk = @(Get-RiskFindingRows)
        foreach ($sev in @('Critical','High','Medium')) {
            $n = @($risk | Where-Object { $_.Severity -eq $sev }).Count
            if ($n -gt 0) { Write-ScriptOutput ("{0} finding(s): {1}" -f $sev, $n) -Level $(if ($sev -eq 'Medium') { 'Warning' } else { 'Error' }) }
        }

        $toolCounts = @{}
        foreach ($r in $recs) {
            if (-not $r.Record) { continue }
            foreach ($m in $r.Record.ProtectedBy) {
                $k = "$($m.tool)$(if ($m.inferred) { ' [inferred]' })"
                if (-not $toolCounts.ContainsKey($k)) { $toolCounts[$k] = 0 }
                $toolCounts[$k]++
            }
        }
        if ($toolCounts.Count -gt 0) {
            Write-ScriptOutput "Backup tools / mechanisms detected:" -Level Info
            foreach ($k in ($toolCounts.Keys | Sort-Object { -$toolCounts[$_] })) {
                Write-ScriptOutput ("  {0}: {1} resource(s)" -f $k, $toolCounts[$k]) -Level Info
            }
            Write-ScriptOutput "  Note: AWS does not report which product created a snapshot, so tool identity is inferred from tags, names, descriptions and snapshot cadence written by that product. Entries marked [inferred] are indications, not confirmation. See the 'How To Read' worksheet." -Level Info
        }

        if ($script:CollectionGaps.Count -gt 0) {
            Write-ScriptOutput ("{0} data collection gap(s) recorded (missing modules or permissions). Affected resources may show NotAssessed; see the JSON collectionGaps section." -f $script:CollectionGaps.Count) -Level Warning
        }
    }
    catch {
        Write-ScriptOutput "Could not write protection summary: $_" -Level Warning
    }
}

# ---------------------------------------------------------------------------
# Public entry points used by CVAWSCloudSizingScript.ps1
# ---------------------------------------------------------------------------
function Initialize-ProtectionAssessment {
    param(
        [int]$FreshHours = 48,
        [int]$StaleDays = 7,
        [int]$MinRetentionDays = 7,
        [string]$SignatureFile,
        [string]$Regions
    )

    $script:ProtCfg = @{
        FreshHours = $FreshHours; StaleDays = $StaleDays; MinRetentionDays = $MinRetentionDays
        SignatureFile = $SignatureFile; Regions = $Regions
    }
    $script:ProtectionContext = @{}
    $script:ProtectionStore = @{}
    $script:CollectionGaps = [System.Collections.ArrayList]::new()
    $script:CollectionGapIndex = @{}
    $script:AuroraSizeCounted = @{}
    $script:ToolSignatures = @($script:BuiltInToolSignatures)
    $script:CustomSignatureCount = 0

    if ($SignatureFile) {
        try {
            if (-not (Test-Path $SignatureFile)) { throw "File not found: $SignatureFile" }
            $custom = Get-Content -Path $SignatureFile -Raw | ConvertFrom-Json
            $loaded = [System.Collections.ArrayList]::new()
            foreach ($entry in @($custom)) {
                $toolName = if ($entry.PSObject.Properties['tool']) { [string]$entry.tool } else { $null }
                $pattern = if ($entry.PSObject.Properties['pattern']) { [string]$entry.pattern } else { $null }
                if (-not $toolName -or -not $pattern) { continue }
                try { [void][regex]::new($pattern) } catch {
                    Write-ScriptOutput "Signature for '$toolName' has an invalid regex and was skipped: $($_.Exception.Message)" -Level Warning
                    continue
                }
                [void]$loaded.Add(@{ Tool = $toolName; Pattern = $pattern })
            }
            if ($loaded.Count -gt 0) {
                # Custom signatures are evaluated first so they win ties against the built-ins.
                $script:ToolSignatures = @($loaded) + @($script:BuiltInToolSignatures)
                $script:CustomSignatureCount = $loaded.Count
            }
            Write-ScriptOutput "Loaded $($loaded.Count) custom backup-tool signature(s) from $SignatureFile" -Level Success
        }
        catch {
            Write-ScriptOutput "Could not load -SignatureFile '$SignatureFile': $($_.Exception.Message). Using built-in signatures only." -Level Warning
        }
    }

    foreach ($optionalModule in @('AWS.Tools.Backup','AWS.Tools.DLM')) {
        if (-not (Get-Module -ListAvailable -Name $optionalModule)) {
            Write-ScriptOutput "Optional module $optionalModule is not installed. Protection assessment will be limited and affected resources will show NotAssessed. Install with: Install-Module $optionalModule -Scope CurrentUser" -Level Warning
        }
    }

    $script:ProtectionReady = $true
    Write-ScriptOutput "Data protection assessment enabled (v$script:ProtScriptVersion). Assessed services: $($script:ProtAssessedServices -join ', '). Thresholds: fresh <= ${FreshHours}h, stale > ${StaleDays}d, min retention ${MinRetentionDays}d." -Level Success
    return $true
}

function Get-ProtectionDetailColumns {
    if (-not $script:ProtectionReady) { return @() }
    return $script:ProtectionColumns
}

function Add-ResourceProtection {
    <#
        Called by the sizing script once it has built an inventory object for a resource.
        Assesses that resource and attaches the protection columns. Any failure is contained
        here so that the inventory run always completes.
    #>
    param(
        [string]$Service,
        $Item,
        $Object,
        $Credential,
        [string]$Region,
        $AccountInfo,
        [string]$AccountAlias,
        $Extra
    )

    if (-not $script:ProtectionReady -or -not $Object) { return }

    try {
        $sizeBytes = 0.0
        if ($Object.PSObject.Properties['SizeGiB'] -and $null -ne $Object.SizeGiB) { $sizeBytes = [double]$Object.SizeGiB * 1GB }

        $record = switch ($Service) {
            'EC2' {
                Get-Ec2InstanceProtection -Item $Item -Volumes $(if ($Extra) { $Extra.Volumes } else { @() }) -Credential $Credential `
                    -Region $Region -AccountInfo $AccountInfo -AccountAlias $AccountAlias -SizeBytes $sizeBytes
            }
            'UnattachedVolumes' {
                Get-UnattachedVolumeProtection -Item $Item -Credential $Credential -Region $Region -AccountInfo $AccountInfo -AccountAlias $AccountAlias -SizeBytes $sizeBytes
            }
            'RDS' {
                Get-RdsInstanceProtection -Item $Item -Credential $Credential -Region $Region -AccountInfo $AccountInfo -AccountAlias $AccountAlias -SizeBytes $sizeBytes
            }
            'S3' {
                $objCount = if ($Object.PSObject.Properties['ObjectCount'] -and $null -ne $Object.ObjectCount) { [double]$Object.ObjectCount } else { 0.0 }
                Get-S3BucketProtection -BucketName ([string]$Object.BucketName) -Region ([string]$Object.Region) -Credential $Credential `
                    -AccountInfo $AccountInfo -AccountAlias $AccountAlias -SizeBytes $sizeBytes -ObjectCount $objCount
            }
            default { $null }
        }

        if ($record) { Add-ProtectionColumns -Object $Object -Record $record }
    }
    catch {
        Write-ScriptOutput "Protection assessment failed for $Service resource: $($_.Exception.Message)" -Level Warning
    }
}

function Add-ProtectionSheets {
    param([System.Collections.IDictionary]$DataSheets, [string]$AccountId)
    if (-not $script:ProtectionReady -or -not $DataSheets) { return }
    try {
        $summary = @(Get-ProtectionSummaryRows -AccountId $AccountId)
        if ($summary.Count -gt 0) { $DataSheets["Protection Summary"] = $summary }
        $risk = @(Get-RiskFindingRows -AccountId $AccountId)
        if ($risk.Count -gt 0) { $DataSheets["Risk Findings"] = $risk }
        $rules = @(Get-RuleReferenceRows -AccountId $AccountId)
        if ($rules.Count -gt 0) { $DataSheets["Rule Reference"] = $rules }
        $glossary = @(Get-ProtectionGlossaryRows)
        if ($glossary.Count -gt 0) { $DataSheets["How To Read"] = $glossary }
    }
    catch {
        Write-ScriptOutput "Could not build protection worksheets: $_" -Level Warning
    }
}
