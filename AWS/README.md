# AWS 

## Overview

This PowerShell Script inventories AWS Services across one or multiple accounts and regions.  
It provides a unified view of key AWS resources, their configurations, and capacity metrics to assist with cost analysis, right-sizing, and capacity planning.

The script collects information for the following services:
- **EC2** — Instances with attached/unattached EBS volumes  
- **S3** — Buckets and storage metrics (size is primarily derived from CloudWatch `BucketSizeBytes`; values may differ from real-time S3 Console size due to CloudWatch metric update intervals)
- **EFS** — Elastic File Systems  
- **FSx** — File systems (ONTAP/SVX, Windows, Lustre, etc.)  
- **RDS** — Database Instances  
- **DynamoDB** — Tables with provisioned throughput details  
- **DocumentDB** — Clusters  
- **Redshift** — Clusters  
- **EKS** — Clusters and Associated PVCs

The script also creates a Cloud Config-style billable resource inventory by querying supported AWS service APIs.

The inventory captures **provisioned size details for applicable services** (and **used size for S3**), along with other configuration and metadata information.  
Results are exported as timestamped Excel workbooks and consolidated ZIP archives for easy sharing and reporting.

## Data Protection Assessment

When `CVAWSProtectionAssessment.ps1` is present in the same folder, the sizing script loads it automatically and additionally reports **whether the inventoried data is protected, by what, and what is wrong with that protection**. If the file is not present, or `-SkipProtectionAssessment` is used, the script produces the sizing inventory only.

**Assessed services:** EC2 and attached EBS volumes, unattached EBS volumes, RDS and Aurora, and S3. Every other inventoried service is reported as `NotAssessed` with a stated reason.

**What it determines for each resource:**
- What holds a recoverable copy — AWS Backup, Data Lifecycle Manager, RDS automated backups and point-in-time recovery, S3 versioning, Object Lock or replication, or a third-party backup product
- How recent the most recent recovery point is, and how long it is retained
- What is wrong with the protection in place, with the remediation for each finding
- What could not be determined, and why

**Protection status values:**

| Status | Meaning |
|---|---|
| `Protected` | A recoverable copy exists and no High or Critical finding applies |
| `AtRisk` | Protection exists but a High or Critical finding applies — for example stale backups or partial volume coverage |
| `Unprotected` | No backup, snapshot, PITR, versioning, replication or AWS Backup coverage was found, and every evidence source was read successfully |
| `NotAssessed` | Protection could not be determined — a permission was denied, a module was missing, an API failed, or the service is not assessed |
| `NotApplicable` | Nothing to protect, for example an instance with only instance-store storage |

Resources are classified by two independent factors. Whether a recoverable copy exists determines `Protected` versus `Unprotected`; findings only determine whether something already protected is downgraded to `AtRisk`. Only High and Critical findings change a status — Medium and Low findings are reported for action but do not reclassify the resource.

**Backup tool identification.** AWS does not record which product created a snapshot, so tool identity is inferred from tags, resource identifiers, descriptions and snapshot cadence, matched against 20 built-in signatures. Every inferred attribution is reported with its basis, confidence and the exact evidence matched, and is flagged as inferred rather than confirmed. Additional signatures can be supplied with `-SignatureFile`.

**Missing evidence is never reported as missing protection.** If a required source cannot be read, the affected resources are reported as `NotAssessed` and the cause is recorded in the `collectionGaps` section of the JSON report, so that a permissions gap is never presented as an absence of backup.

**Rules.** 27 rules are evaluated, covering backup coverage and freshness, retention, deletion protection, immutability and Vault Lock, cross-region copies, replication, encryption, and AWS Backup job failures. The complete catalog — rule ID, severity, business reason and remediation — is published in the **Rule Reference** worksheet and in the `ruleCatalog` section of the JSON report.

## Requirements
- **PowerShell 7**  
  Download: https://github.com/PowerShell/PowerShell/releases  
- **AWS CLI** (for local powershell runs)  
  Install guide: https://docs.aws.amazon.com/cli/latest/userguide/getting-started-install.html  
- **PowerShell Modules**  
  - ImportExcel  
  - AWS.Tools.Common  
  - AWS.Tools.EC2  
  - AWS.Tools.S3  
  - AWS.Tools.SecurityToken  
  - AWS.Tools.IdentityManagement  
  - AWS.Tools.CloudWatch  
  - AWS.Tools.RDS  
  - AWS.Tools.DynamoDBv2  
  - AWS.Tools.Redshift  
  - AWS.Tools.FSx  
  - AWS.Tools.ElasticFileSystem  
  - AWS.Tools.EKS  
  - AWS.Tools.DocDB

- **Optional PowerShell Modules** (data protection assessment)  
  - AWS.Tools.Backup — strongly recommended. Without it, AWS Backup coverage cannot be ruled out and resources with no other evidence are reported as `NotAssessed` rather than `Unprotected`.  
  - AWS.Tools.DLM — lists Data Lifecycle Manager policies. Without it, DLM-created snapshots are still recognized by their `aws:dlm` tags.
  
Execution Instructions
----------------------

Two ways to run the AWS sizing script — CloudShell, Local PowerShell.

Method 1 — Run in AWS CloudShell 
1. Sign in to the AWS Console and open CloudShell.
2. Enter PowerShell:
   ```powershell
   pwsh
   ```
3. (Install ImportExcel in CloudShell)
   ```powershell
   Install-Module -Name ImportExcel -Scope CurrentUser -Force
   ```
   Note: AWS.Tools modules are pre-installed in CloudShell.
4. (Optional) Make executable:
   ```bash
   chmod +x CVAWSCloudSizingScript.ps1
   ```
5. Run using the default IAM role:
   ```powershell
   ./CVAWSCloudSizingScript.ps1 -DefaultProfile -Regions "us-east-1"
   ```
6. Run using uploaded Creds.txt file with profiles:
   ```powershell
   ./CVAWSCloudSizingScript.ps1 -UserSpecifiedProfileNames "Profile1,Profile2" -ProfileLocation "./Creds.txt" -Regions "us-east-1,us-west-2"
   ```


Method 2 — Run locally
1. Install PowerShell 7:
   https://github.com/PowerShell/PowerShell/releases
2. Install AWS CLI:
   https://docs.aws.amazon.com/cli/latest/userguide/getting-started-install.html
3. Install required modules (example consolidated command):
   ```powershell
   # remove any loaded AWSTools modules first (optional)
   Get-Module AWS.Tools.* | Remove-Module -Force

   # install ImportExcel and AWSTools installer then required AWSTools modules
   Install-Module -Name ImportExcel -Scope CurrentUser -Force -Confirm:$false
   Install-Module -Name AWS.Tools.Installer -Scope CurrentUser -Force -Confirm:$false

   Install-AWSToolsModule -Name AWS.Tools.Common,AWS.Tools.EC2,AWS.Tools.S3,AWS.Tools.SecurityToken,AWS.Tools.IdentityManagement,AWS.Tools.CloudWatch,AWS.Tools.RDS,AWS.Tools.DynamoDBv2,AWS.Tools.Redshift,AWS.Tools.FSx,AWS.Tools.ElasticFileSystem,AWS.Tools.EKS,AWS.Tools.DocDB -Scope CurrentUser -CleanUp -Force -Confirm:$false
   ```
4. Verify required modules are installed:
   ```powershell
   Get-Module -ListAvailable AWS.Tools.* , ImportExcel | Select-Object Name, Version, Path
   ```
5. Fix unsigned script error:
   If you encounter the following error when running the script on Windows:
   .\CVAWSCloudSizingScript.ps1 cannot be loaded because it is not digitally signed.
   This is due to PowerShell's execution policy restricting unsigned scripts. To temporarily allow the script to run in the current session, execute the following command in PowerShell (run as Administrator if necessary):

   ```powershell
   Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
   ```
6. Run the script with desired parameters:
   ```powershell
   ./CVAWSCloudSizingScript.ps1 -DefaultProfile -Regions "us-west-2"
   ```

**Common script parameters**
- -DefaultProfile — Uses default AWS CLI profile / CloudShell role.
- -UserSpecifiedProfileNames "Profile1,Profile2" — comma-separated local profiles.
- -AllLocalProfiles — process all local profiles given in Credential File.
- -ProfileLocation "<path>" — shared Credentials file path.
- -CrossAccountRoleName "<RoleName>" — role to assume in target accounts.
- -Regions "us-east-1,us-west-2" — comma-separated regions to query.
- -Services EC2,S3,RDS — Comma-separated list of services to inventory (see **Service Filtering** below).
- -CloudConfigOnly — Collect Cloud Config billable resource inventory without running regular service sizing collectors.
- -ExcludeCloudConfig — Skip Cloud Config billable resource inventory and its report sheets.

**Data protection assessment parameters**
- -OutputFormat Excel|Json|Both — output to produce (default: `Both`). The JSON report requires `CVAWSProtectionAssessment.ps1`.
- -SkipProtectionAssessment — do not load the protection assessment; produce the sizing inventory only.
- -BackupFreshHours 48 — a backup newer than this is considered fresh.
- -BackupStaleDays 7 — a backup older than this is considered stale and raises a High finding.
- -MinRetentionDays 7 — retention shorter than this raises a finding.
- -SignatureFile "<path>" — JSON file of additional backup tool signatures, in the form `[ { "tool": "AcmeBackup", "pattern": "acme|acmebkp" } ]`.


**Service Filtering:**

By default, the script inventories **all available services**. To inventory only specific services, use the `-Services` parameter.

**Supported Services:**
- `EC2` — EC2 instances and attached/unattached EBS volumes
- `S3` — S3 buckets and storage metrics (size is primarily derived from CloudWatch `BucketSizeBytes`; values may differ from real-time S3 Console size due to CloudWatch metric update intervals)
- `EFS` — Elastic File Systems
- `FSX` — FSx file systems (Windows, ONTAP, Lustre, etc.)
- `FSX_SVM` — FSx ONTAP Storage Virtual Machines and volumes
- `RDS` — RDS database instances and Aurora clusters
- `DynamoDB` — DynamoDB tables with provisioned throughput
- `DocumentDB` — DocumentDB clusters
- `Redshift` — Redshift clusters
- `EKS` — EKS clusters and associated PVCs
- `UnattachedVolumes` — Unattached EBS volumes

**Service Filtering Examples:**
```powershell
# Inventory only EC2 and S3 (without quotes - with tab completion)
./CVAWSCloudSizingScript.ps1 -DefaultProfile -Regions "us-east-1" -Services EC2,S3

# Inventory all services (default behavior - same as not specifying -Services)
./CVAWSCloudSizingScript.ps1 -DefaultProfile -Regions "us-east-1" -Services All
```
- **Note – Without quotes** `./CVAWSCloudSizingScript.ps1 -Services EC2,S3` — Enables PowerShell tab-completion for service names

**Cloud Config Only:**

Use the `-CloudConfigOnly` parameter to collect only the Cloud Config billable resource inventory, skipping regular service sizing collectors. When this parameter is specified, the `-Services` parameter is ignored.

**Cloud Config Only Example:**
```powershell
# Collect only Cloud Config billable resource inventory
./CVAWSCloudSizingScript.ps1 -DefaultProfile -Regions "us-east-1" -CloudConfigOnly
```

**Exclude Cloud Config:**

Use `-ExcludeCloudConfig` to run the selected service collectors without collecting Cloud Config billable resources or adding their report sheets. Without `-Services`, all regular services are collected. This switch cannot be combined with `-CloudConfigOnly`.

```powershell
./CVAWSCloudSizingScript.ps1 -DefaultProfile -Regions "us-east-1" -Services EC2,S3 -ExcludeCloudConfig
```

**Credential Files:**
- Creds.txt (AWS shared credentials format)
```ini
[Profile1]
aws_access_key_id = <AccessKey1>
aws_secret_access_key = <SecretKey1>

[Profile2]
aws_access_key_id = <AccessKey2>
aws_secret_access_key = <SecretKey2>
```

- Accounts.txt (one AWS account ID per line, no commas):
```text
123456789012
987654321098
555555555555
```

**Example invocations:**
```powershell
# CloudShell using CloudShell role (default IAM role)
./CVAWSCloudSizingScript.ps1 -DefaultProfile -Regions "us-east-1"

# CloudShell using uploaded credentials file
./CVAWSCloudSizingScript.ps1 -UserSpecifiedProfileNames "Profile1" -ProfileLocation "./Creds.txt" -Regions "us-east-1"

# Local, using specific credential file and profiles
./CVAWSCloudSizingScript.ps1 -UserSpecifiedProfileNames "prod,dev" -ProfileLocation "./Creds.txt" -Regions "us-east-1,us-west-2"

# Cross-account role using file with account IDs [CloudShell]
./CVAWSCloudSizingScript.ps1 -CrossAccountRoleName "InventoryRole" -UserSpecifiedAccounts "123456789012" -Regions "us-east-1"

# Inventory only S3, EC2, and UnattachedVolumes
./CVAWSCloudSizingScript.ps1 -UserSpecifiedProfileNames "prod,dev" -ProfileLocation ".\Creds.txt" -Regions "us-east-2" -Services S3,EC2,UnattachedVolumes

# Collect only Cloud Config billable resource inventory
./CVAWSCloudSizingScript.ps1 -DefaultProfile -Regions "us-east-1" -CloudConfigOnly

# Sizing inventory only - skip the data protection assessment
./CVAWSCloudSizingScript.ps1 -DefaultProfile -Regions "us-east-1" -SkipProtectionAssessment

# JSON protection report only, with a stricter backup freshness expectation
./CVAWSCloudSizingScript.ps1 -DefaultProfile -Regions "us-east-1" -OutputFormat Json -BackupStaleDays 3

# Add custom backup tool signatures
./CVAWSCloudSizingScript.ps1 -DefaultProfile -Regions "us-east-1" -SignatureFile ".\signatures.json"

```


Outputs
-------
Files are written to the working directory with timestamps:
- `<AccountId>_summary_YYYY-MM-DD_HHMMSS.xlsx` — per-account Excel summary & detail sheets(EC2, S3, RDS, FSx, EFS, DynamoDB, Redshift, EKS)
- `comprehensive_all_aws_accounts_summary_YYYY-MM-DD_HHMMSS.xlsx` — consolidated workbook
- `aws_sizing_script_output_YYYY-MM-DD_HHMMSS.log` — execution log
- `aws_sizing_results_YYYY-MM-DD_HHMMSS.zip` — ZIP archive 

**Additional outputs when the data protection assessment is loaded:**
- `aws_protection_report_YYYY-MM-DD_HHMMSS.json` — complete machine-readable report: every resource with its size, protection status, the mechanisms protecting it with supporting evidence, all findings, collection gaps, backup infrastructure detail, and the full rule catalog. Produced unless `-OutputFormat Excel` is specified.
- Four worksheets at the front of each workbook:
  - **Protection Summary** — counts and data volume by status, per service
  - **Risk Findings** — one row per finding with severity, detail and remediation
  - **Rule Reference** — all 27 rules, which of them set `AtRisk`, and occurrences in this report
  - **How To Read** — definitions of every status, severity, detection basis and confidence level
- Protection columns on the EC2, S3, RDS and Unattached Volume detail sheets: `ProtectionStatus`, `ProtectedBy`, `DetectedTools`, `LastBackupTimeUtc`, `BackupAgeHours`, `RetentionDays`, `FindingCount`, `HighestSeverity`, `TopFinding`
- A protection and risk summary printed at the end of the run


Required IAM Permissions
-------
The executing user/role must have the following IAM permissions for the script to run successfully.

```json
{
    "Version": "2012-10-17",
    "Statement": [
        {
            "Effect": "Allow",
            "Action": [
                "sts:GetCallerIdentity",
                "sts:AssumeRole",
                "iam:ListAccountAliases",
                "ec2:DescribeRegions",
                "ec2:DescribeInstances",
                "ec2:DescribeVolumes",
                "ec2:DescribeTags",
                "s3:GetBucketLocation",
                "s3:ListAllMyBuckets",
                "s3:GetBucketTagging",
                "s3:ListBucket",
                "cloudwatch:GetMetricStatistics",
                "cloudwatch:ListMetrics",
                "elasticfilesystem:DescribeFileSystems",
                "elasticfilesystem:ListTagsForResource",
                "elasticfilesystem:DescribeTags",
                "fsx:DescribeFileSystems",
                "fsx:DescribeVolumes",
                "fsx:ListTagsForResource",
                "fsx:DescribeStorageVirtualMachines",
                "rds:DescribeDBInstances",
                "rds:DescribeDBClusters",
                "rds:ListTagsForResource",
                "dynamodb:ListTables",
                "dynamodb:DescribeTable",
                "dynamodb:ListTagsOfResource",
                "redshift:DescribeClusters",
                "redshift:DescribeTags",
                "eks:ListClusters",
                "eks:DescribeCluster",
                "eks:ListNodegroups",
                "eks:ListTagsForResource"
            ],
            "Resource": "*"
        }
    ]
}
```

**Additional IAM permissions for the data protection assessment**

These are required only when `CVAWSProtectionAssessment.ps1` is used. Without them the assessment still runs, but the affected resources are reported as `NotAssessed` rather than `Unprotected`, and the cause is recorded in the `collectionGaps` section of the JSON report.

```json
{
    "Version": "2012-10-17",
    "Statement": [
        {
            "Effect": "Allow",
            "Action": [
                "backup:ListProtectedResources",
                "backup:ListBackupPlans",
                "backup:GetBackupPlan",
                "backup:ListBackupVaults",
                "backup:DescribeRegionSettings",
                "backup:ListBackupJobs",
                "dlm:GetLifecyclePolicies",
                "dlm:GetLifecyclePolicy",
                "ec2:DescribeSnapshots",
                "rds:DescribeDBSnapshots",
                "rds:DescribeDBClusterSnapshots",
                "s3:GetBucketVersioning",
                "s3:GetBucketObjectLockConfiguration",
                "s3:GetReplicationConfiguration",
                "s3:GetLifecycleConfiguration",
                "s3:GetBucketPublicAccessBlock",
                "s3:GetEncryptionConfiguration"
            ],
            "Resource": "*"
        }
    ]
}
```

| Permission group | Used for |
|---|---|
| `backup:*` | AWS Backup coverage, plans and schedules, vault lock status, resource type opt-in, and backup job failures in the last 30 days |
| `dlm:*` | Data Lifecycle Manager snapshot policies and their state |
| `ec2:DescribeSnapshots` | EBS snapshot evidence, including which tool created each snapshot and the snapshot cadence |
| `rds:DescribeDBSnapshots`, `rds:DescribeDBClusterSnapshots` | RDS and Aurora snapshot evidence and third-party tool identification |
| `s3:Get*` | Bucket versioning, Object Lock, replication, lifecycle rules, public access block and default encryption |

**Important: EKS (Kubernetes Workload)**
- To collect in-cluster workload details (such as PVCs, Nodes), the executing IAM User/Role must be added to the EKS cluster’s `aws-auth` ConfigMap with appropriate Kubernetes Role-Based Access Control permissions. Otherwise, only basic cluster metadata will be available.

Example `aws-auth` ConfigMap
```yaml
apiVersion: v1
kind: ConfigMap
metadata:
  name: aws-auth
  namespace: kube-system
data:
  mapUsers: '[{
      "userarn": "arn:aws:iam::123456789012:user/ScriptUser1",
      "username": "scriptuser1",
      "groups": ["system:masters"]
    },
    {
      "userarn": "arn:aws:iam::123456789012:user/ScriptUser2",
      "username": "scriptuser2",
      "groups": ["system:masters"]
    }]'
  mapRoles: |
    - rolearn: arn:aws:iam::123456789012:role/ScriptUserRole
      username: system:node:{{EC2PrivateDNSName}}
      groups:
        - system:bootstrappers
        - system:nodes
```        
- mapUsers — Maps IAM users to Kubernetes groups.
- mapRoles — Maps IAM roles (e.g., node instance roles) to Kubernetes groups.
- system:masters — Grants full cluster-admin permissions.

