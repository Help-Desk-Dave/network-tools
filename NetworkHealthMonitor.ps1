<#
.SYNOPSIS
    Automated Network Health Monitor script.

.DESCRIPTION
    This script acts as an automated Network Health Monitor. It pings a predefined list
    of servers, checks common ports, retrieves the status of critical Windows services,
    and gathers current CPU and Memory usage. The results are outputted to a clean,
    color-coded HTML report.

    The script features:
    - Preflight checks to determine the best querying method (CIM vs. WMI).
    - Connectivity and permission checks, with automated credential prompting if required.
    - Extensive inline comments explaining the logic.
    - Modular functions so it is easy to add/remove servers, services, and ports.

.EXAMPLE
    .\NetworkHealthMonitor.ps1 -ComputerName "localhost", "Server01" -OutputPath "C:\temp\NetworkHealthReport.html"
#>

[CmdletBinding()]
param (
    # List of servers or IP addresses to monitor
    [string[]]$ComputerName = @("localhost"),

    # List of common critical services to check
    [string[]]$Services = @("WinRM", "LanmanServer", "Spooler", "TermService"),

    # List of common ports to test (e.g., HTTP, HTTPS, RDP, WinRM)
    [int[]]$Ports = @(80, 443, 3389, 5985),

    # The default location to save the HTML report
    [string]$OutputPath = "C:\temp\NetworkHealthReport.html"
)

# -------------------------------------------------------------------------
# HELPER FUNCTIONS
# -------------------------------------------------------------------------

<#
    .SYNOPSIS
    Performs a preflight check to determine the best querying method (CIM vs. WMI).
    .DESCRIPTION
    CIM cmdlets (Get-CimInstance) are the modern standard in PowerShell 3.0 and newer,
    offering better performance and standardized management over WS-Man. WMI cmdlets
    (Get-WmiObject) rely on DCOM and are deprecated in newer versions, but are kept
    for legacy (PS 2.0) support. This function checks the local PS version to decide.
#>
function Get-QueryMethod {
    if ($PSVersionTable.PSVersion.Major -ge 3) {
        Write-Verbose "Preflight: PowerShell version is 3.0 or higher. Using CIM cmdlets."
        return "CIM"
    }
    else {
        Write-Verbose "Preflight: PowerShell version is below 3.0. Falling back to WMI cmdlets."
        return "WMI"
    }
}

<#
    .SYNOPSIS
    Tests administrative access to the remote machine via WMI/CIM.
    .DESCRIPTION
    Attempts a lightweight WMI/CIM query to the remote machine. If Access is Denied,
    it prompts the user for credentials so that subsequent queries can succeed.
#>
function Get-ValidCredential {
    param (
        [string]$Computer,
        [string]$QueryMethod
    )

    # We will try to query Win32_OperatingSystem as a test.
    $accessGranted = $false
    $credential = $null

    try {
        if ($QueryMethod -eq "CIM") {
            # ErrorAction Stop ensures we catch access issues immediately
            $null = Get-CimInstance -ClassName Win32_OperatingSystem -ComputerName $Computer -ErrorAction Stop
        } else {
            $null = Get-WmiObject -Class Win32_OperatingSystem -ComputerName $Computer -ErrorAction Stop
        }
        $accessGranted = $true
        Write-Verbose "Access to $Computer verified with current user context."
    }
    catch {
        Write-Warning "Access to $Computer failed with current credentials. Prompting for new credentials..."
        # If access fails, assume it's a permission issue and prompt for credentials.
        try {
            # Note: In an unattended environment, Get-Credential might fail or hang without a UI.
            # However, for an interactive script run, this successfully prompts the user.
            $credential = Get-Credential -Message "Please enter administrator credentials for $Computer"

            # Re-test with the new credentials
            if ($QueryMethod -eq "CIM") {
                # Create a temporary CIM session to test the credential
                $cimSessionOption = New-CimSessionOption -Protocol DCOM
                $cimSession = New-CimSession -ComputerName $Computer -Credential $credential -SessionOption $cimSessionOption -ErrorAction Stop
                $null = Get-CimInstance -ClassName Win32_OperatingSystem -CimSession $cimSession -ErrorAction Stop
                Remove-CimSession -CimSession $cimSession
            } else {
                $null = Get-WmiObject -Class Win32_OperatingSystem -ComputerName $Computer -Credential $credential -ErrorAction Stop
            }
            $accessGranted = $true
            Write-Verbose "Access to $Computer verified with provided credentials."
        } catch {
            Write-Warning "Failed to connect to $Computer even with provided credentials: $($_.Exception.Message)"
        }
    }

    return @{
        HasAccess  = $accessGranted
        Credential = $credential
    }
}

<#
    .SYNOPSIS
    Pings the computer to check if it's online.
#>
function Get-PingStatus {
    param ([string]$Computer)

    try {
        # Test-Connection checks basic network reachability (ICMP Ping)
        $ping = Test-Connection -ComputerName $Computer -Count 1 -Quiet -ErrorAction Stop
        return $ping
    } catch {
        return $false
    }
}

<#
    .SYNOPSIS
    Tests a specific TCP port to see if it is open and listening.
#>
function Get-PortStatus {
    param (
        [string]$Computer,
        [int]$Port
    )

    try {
        # Using Test-NetConnection if available (Windows 8/Server 2012+), otherwise fallback to .NET TCPClient
        if (Get-Command Test-NetConnection -ErrorAction SilentlyContinue) {
            $result = Test-NetConnection -ComputerName $Computer -Port $Port -InformationLevel Quiet -WarningAction SilentlyContinue
            return $result
        } else {
            # Fallback for older PowerShell environments without Test-NetConnection
            $tcpClient = New-Object System.Net.Sockets.TcpClient
            $connect = $tcpClient.BeginConnect($Computer, $Port, $null, $null)
            $wait = $connect.AsyncWaitHandle.WaitOne(1000, $false) # 1 second timeout
            if (-not $wait) {
                $tcpClient.Close()
                return $false
            } else {
                $tcpClient.EndConnect($connect)
                $tcpClient.Close()
                return $true
            }
        }
    } catch {
        return $false
    }
}

<#
    .SYNOPSIS
    Retrieves CPU and Memory utilization utilizing the determined query method.
#>
function Get-SystemMetrics {
    param (
        [string]$Computer,
        [string]$QueryMethod,
        [System.Management.Automation.PSCredential]$Credential
    )

    $metrics = @{ CPU = "N/A"; Memory = "N/A" }

    try {
        if ($QueryMethod -eq "CIM") {
            # Setup CIM Session if credential is provided
            $cimParams = @{ ComputerName = $Computer; ErrorAction = "Stop" }
            if ($Credential) {
                $sessionOption = New-CimSessionOption -Protocol Default
                $cimSession = New-CimSession -ComputerName $Computer -Credential $Credential -SessionOption $sessionOption
                $cimParams = @{ CimSession = $cimSession; ErrorAction = "Stop" }
            }

            # Query Win32_Processor for CPU Load Percentage
            # We average the LoadPercentage if there are multiple CPUs on the system
            $cpuData = Get-CimInstance -ClassName Win32_Processor @cimParams
            if ($cpuData) {
                $cpuUsage = ($cpuData | Measure-Object -Property LoadPercentage -Average).Average
                $metrics.CPU = "$([math]::Round($cpuUsage, 2)) %"
            }

            # Query Win32_OperatingSystem for Memory stats
            $memData = Get-CimInstance -ClassName Win32_OperatingSystem @cimParams
            if ($memData) {
                $totalMem = $memData.TotalVisibleMemorySize
                $freeMem = $memData.FreePhysicalMemory
                $usedMem = $totalMem - $freeMem
                $memUsage = ($usedMem / $totalMem) * 100
                $metrics.Memory = "$([math]::Round($memUsage, 2)) %"
            }

            # Cleanup CIM Session
            if ($Credential -and $cimSession) { Remove-CimSession -CimSession $cimSession }
        }
        else {
            # WMI Fallback logic
            $wmiParams = @{ Class = "Win32_Processor"; ComputerName = $Computer; ErrorAction = "Stop" }
            if ($Credential) { $wmiParams.Credential = $Credential }

            $cpuData = Get-WmiObject @wmiParams
            if ($cpuData) {
                $cpuUsage = ($cpuData | Measure-Object -Property LoadPercentage -Average).Average
                $metrics.CPU = "$([math]::Round($cpuUsage, 2)) %"
            }

            $wmiParams.Class = "Win32_OperatingSystem"
            $memData = Get-WmiObject @wmiParams
            if ($memData) {
                $totalMem = $memData.TotalVisibleMemorySize
                $freeMem = $memData.FreePhysicalMemory
                $usedMem = $totalMem - $freeMem
                $memUsage = ($usedMem / $totalMem) * 100
                $metrics.Memory = "$([math]::Round($memUsage, 2)) %"
            }
        }
    }
    catch {
        Write-Warning "Failed to retrieve metrics for $Computer : $($_.Exception.Message)"
    }

    return $metrics
}

<#
    .SYNOPSIS
    Retrieves the status of the specified Windows services.
#>
function Get-TargetServiceStatus {
    param (
        [string]$Computer,
        [string[]]$Services,
        [string]$QueryMethod,
        [System.Management.Automation.PSCredential]$Credential
    )

    $serviceResults = @()

    foreach ($svc in $Services) {
        $status = "Not Found"
        try {
            if ($QueryMethod -eq "CIM") {
                $cimParams = @{ ClassName = "Win32_Service"; Filter = "Name='$svc'"; ComputerName = $Computer; ErrorAction = "Stop" }
                if ($Credential) {
                    $sessionOption = New-CimSessionOption -Protocol Default
                    $cimSession = New-CimSession -ComputerName $Computer -Credential $Credential -SessionOption $sessionOption
                    $cimParams = @{ ClassName = "Win32_Service"; Filter = "Name='$svc'"; CimSession = $cimSession; ErrorAction = "Stop" }
                }
                $serviceObj = Get-CimInstance @cimParams
                if ($serviceObj) { $status = $serviceObj.State }
                if ($Credential -and $cimSession) { Remove-CimSession -CimSession $cimSession }
            }
            else {
                $wmiParams = @{ Class = "Win32_Service"; Filter = "Name='$svc'"; ComputerName = $Computer; ErrorAction = "Stop" }
                if ($Credential) { $wmiParams.Credential = $Credential }
                $serviceObj = Get-WmiObject @wmiParams
                if ($serviceObj) { $status = $serviceObj.State }
            }
        }
        catch {
            $status = "Error"
        }

        # Create a custom object to hold the service status
        $serviceResults += [PSCustomObject]@{
            ServiceName = $svc
            Status      = $status
        }
    }

    return $serviceResults
}


# -------------------------------------------------------------------------
# MAIN EXECUTION
# -------------------------------------------------------------------------

Write-Host "Starting Network Health Monitor..." -ForegroundColor Cyan

# 1. Ensure Output Directory Exists
# This safely checks if the directory in OutputPath exists and creates it if missing.
$outputDir = Split-Path $OutputPath
if (-not (Test-Path $outputDir)) {
    Write-Host "Creating output directory: $outputDir"
    New-Item -ItemType Directory -Path $outputDir | Out-Null
}

# 2. Determine Query Method (Preflight)
# Automatically decide between CIM and WMI to ensure broad compatibility.
$QueryMethod = Get-QueryMethod
Write-Host "Selected Query Method: $QueryMethod" -ForegroundColor DarkGray

# Array to hold all final report data
$ReportData = @()

foreach ($Computer in $ComputerName) {
    Write-Host "`nProbing $Computer..." -ForegroundColor Yellow

    # Initialize data object for this server with default "Down/Denied" states
    $serverData = [PSCustomObject]@{
        ComputerName = $Computer
        PingStatus   = "Down"
        Access       = "Denied"
        CPU          = "N/A"
        Memory       = "N/A"
        Ports        = @()
        Services     = @()
    }

    # 3. Check Ping Status
    $isOnline = Get-PingStatus -Computer $Computer
    if ($isOnline) {
        $serverData.PingStatus = "Up"
        Write-Host "  Ping: Up" -ForegroundColor Green

        # 4. Check Access and Prompt Credentials if needed
        $accessCheck = Get-ValidCredential -Computer $Computer -QueryMethod $QueryMethod
        if ($accessCheck.HasAccess) {
            $serverData.Access = "Granted"
            $credToUse = $accessCheck.Credential

            # 5. Get Metrics
            Write-Host "  Gathering CPU/Memory metrics..."
            $metrics = Get-SystemMetrics -Computer $Computer -QueryMethod $QueryMethod -Credential $credToUse
            $serverData.CPU = $metrics.CPU
            $serverData.Memory = $metrics.Memory

            # 6. Check Services
            Write-Host "  Checking Services..."
            $serverData.Services = Get-TargetServiceStatus -Computer $Computer -Services $Services -QueryMethod $QueryMethod -Credential $credToUse
        } else {
            Write-Host "  WMI/CIM Access Denied. Skipping metrics and services." -ForegroundColor Red
        }

        # 7. Check Ports (can be done regardless of WMI/CIM access since it's just raw TCP)
        Write-Host "  Checking Ports..."
        foreach ($p in $Ports) {
            $portOpen = Get-PortStatus -Computer $Computer -Port $p
            $serverData.Ports += [PSCustomObject]@{
                Port   = $p
                Status = if ($portOpen) { "Open" } else { "Closed" }
            }
        }
    } else {
        Write-Host "  Ping: Down. Skipping further checks." -ForegroundColor Red
    }

    $ReportData += $serverData
}

# -------------------------------------------------------------------------
# HTML GENERATION
# -------------------------------------------------------------------------
Write-Host "`nGenerating HTML Report..." -ForegroundColor Cyan

# Define CSS for clean, color-coded tables
# Note: We use CSS classes for dynamic color coding (e.g. green for "Up", red for "Down").
$htmlHead = @"
<style>
    body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background-color: #f4f4f9; color: #333; margin: 20px; }
    h1 { color: #2c3e50; border-bottom: 2px solid #3498db; padding-bottom: 10px; }
    h2 { color: #2980b9; margin-top: 30px; }
    table { border-collapse: collapse; width: 100%; margin-bottom: 20px; background-color: #fff; box-shadow: 0 2px 5px rgba(0,0,0,0.1); }
    th, td { text-align: left; padding: 12px; border: 1px solid #ddd; }
    th { background-color: #3498db; color: white; }
    tr:nth-child(even) { background-color: #f2f2f2; }
    .status-up { color: white; background-color: #27ae60; font-weight: bold; text-align: center; border-radius: 4px; padding: 4px; display: inline-block; min-width: 80px;}
    .status-down { color: white; background-color: #e74c3c; font-weight: bold; text-align: center; border-radius: 4px; padding: 4px; display: inline-block; min-width: 80px;}
    .status-warn { color: white; background-color: #f39c12; font-weight: bold; text-align: center; border-radius: 4px; padding: 4px; display: inline-block; min-width: 80px;}
    .summary-card { background: #ecf0f1; padding: 15px; border-left: 5px solid #3498db; margin-bottom: 20px; }
</style>
"@

# Start assembling the HTML Body
$htmlBody = "<h1>Network Health Monitor Report</h1>"
$htmlBody += "<div class='summary-card'><strong>Report Generated:</strong> $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')<br/><strong>Query Method Used:</strong> $QueryMethod</div>"

# Loop through each server to build its section in the HTML
foreach ($server in $ReportData) {
    $htmlBody += "<h2>Server: $($server.ComputerName)</h2>"

    # Evaluate Ping & Access class tags
    $pingClass = if ($server.PingStatus -eq "Up") { "status-up" } else { "status-down" }
    $accessClass = if ($server.Access -eq "Granted") { "status-up" } else { "status-down" }

    # Core system info table
    $htmlBody += "<table><tr><th>Metric</th><th>Status / Value</th></tr>"
    $htmlBody += "<tr><td>Ping Status</td><td><span class='$pingClass'>$($server.PingStatus)</span></td></tr>"
    $htmlBody += "<tr><td>WMI/CIM Access</td><td><span class='$accessClass'>$($server.Access)</span></td></tr>"

    # Only display CPU/Memory if we successfully accessed WMI/CIM
    if ($server.PingStatus -eq "Up" -and $server.Access -eq "Granted") {
        $htmlBody += "<tr><td>CPU Usage</td><td>$($server.CPU)</td></tr>"
        $htmlBody += "<tr><td>Memory Usage</td><td>$($server.Memory)</td></tr>"
    }
    $htmlBody += "</table>"

    # Services Table - display if we retrieved any service data
    if ($server.Services.Count -gt 0) {
        $htmlBody += "<h3>Services</h3>"
        $htmlBody += "<table><tr><th>Service Name</th><th>Status</th></tr>"
        foreach ($svc in $server.Services) {
            # Check state and assign the relevant color class
            $svcStatusClass = if ($svc.Status -eq "Running") { "status-up" }
                              elseif ($svc.Status -eq "Stopped") { "status-down" }
                              else { "status-warn" }
            $htmlBody += "<tr><td>$($svc.ServiceName)</td><td><span class='$svcStatusClass'>$($svc.Status)</span></td></tr>"
        }
        $htmlBody += "</table>"
    }

    # Ports Table - display if we retrieved port data
    if ($server.Ports.Count -gt 0) {
        $htmlBody += "<h3>Ports</h3>"
        $htmlBody += "<table><tr><th>Port Number</th><th>Status</th></tr>"
        foreach ($port in $server.Ports) {
            # Assign color class based on port being Open/Closed
            $portStatusClass = if ($port.Status -eq "Open") { "status-up" } else { "status-down" }
            $htmlBody += "<tr><td>$($port.Port)</td><td><span class='$portStatusClass'>$($port.Status)</span></td></tr>"
        }
        $htmlBody += "</table>"
    }
}

# Wrap the assembled string in standard HTML tags
$finalHtml = "<html><head><title>Network Health Report</title>$htmlHead</head><body>$htmlBody</body></html>"

# Save to output file with UTF8 encoding
$finalHtml | Out-File -FilePath $OutputPath -Encoding UTF8 -Force

Write-Host "Report successfully generated at: $OutputPath" -ForegroundColor Green
Write-Host "Done." -ForegroundColor Cyan
