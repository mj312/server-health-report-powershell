<#===================================================================================================================
Intro: This PowerShell script produces a report that shows drive, RAM, and CPU usage as well as uptime
        for a list of servers fed to it in a .csv file.
        You can have the report include an "Overview" section that lists any of the items noted above
        if they are in a warning or critical state. You determine the values to identify those states.
        For example, setting the "$Warning" variable to 15 will trigger the report to highlight any drive
        that is below 15% available space to be color coded in the color you designate in $BGColorWarn.
        You can also disable the "Overview" section entirely if it is of no value to you.
        Variable definitions are described below with the section below that for setting your preferences.
        The server list file contains the server name and description, one per line, comma separated, as
        shown below:
        Server1,IP add or any other descrption
=====================================================================================================================
In the section following this one, edit these variables with your preferences:
            $DateStamp = Your preferred format for showing the date in the report
           $ServerList = .CSV file with the list of server names and descriptions for the report; one per line
       $ReportFileName = Completed report filename
   $ReportFileOverview = Report filename showing just the Overview
      $ReportFileStats = Report filename showing just the server devices queried and their results
          $ReportTitle = Title of the report - shown at the top of the generated HTML file
           $BGColorTbl = Background color for tables
          $BGColorGood = Background color for "Good" results - #4CBB17 is a shade of green
          $BGColorWarn = Background color for "Warning" results - #FFFC33 is a shade of yellow
          $BGColorCrit = Background color for "Critical" results - #FF0000 is red
         $UptimeDayMax = Number of days of uptime to be alerted to if exceeded
              $RAMFree = Percentage of free RAM to be alerted to if less than
              $Warning = Free drive space % to indicate Warning (Yellow) in report - must be more than $Critical amount
             $Critical = Free drive space % to indicate Critical (RED) in report - must be less than $Warning amount
$ErrorActionPreference = Set default error action to 'Stop' for error handling
              $EmailTo = Email recipient
            $EmailFrom = Email "from" address
         $EmailSubject = Email subject
      $EmailAttachment = Email the report as an attachment? Yes or No - will aslo be included in the HTML body
           $SMTPServer = SMTP server
       $OverviewOption = Do you want to include the Overvew section on the report? Yes or No
        $global:Alerts = Global counter for tracking the number of alerts
======================================================================================================================#>
$ComputerName = $($env:COMPUTERNAME)
if ($PSScriptRoot) { $ScriptPath = $PSScriptRoot } else { $ScriptPath = (Get-Location).Path }
$global:Alerts = 0

<#==============================
Edit these with your preferences
==============================#>
$DateStamp = (Get-Date -Format D)
$ServerListFile = Join-Path $ScriptPath "ServerList.csv"
if (-not (Test-Path $ServerListFile)) { throw "Server list not found: $ServerListFile" }
$ServerList = Import-CSV $ServerListFile –Header Server, Description
$ReportFileName = "$ScriptPath\ServerHealthReport.html"
$ReportFileOverview = "$ScriptPath\ServerHealthReport1.html"
$ReportFileStats = "$ScriptPath\ServerHealthReport2.html"
$ReportTitle = "Server Health Report"
$BGColorTbl = "#eef2f6"
$BGColorGood = "#3a8a67"
$BGColorWarn = "#b58218"
$BGColorCrit = "#bf4438"
$UptimeDayMax = 365
$RAMFree = 15
$Warning = 15
$Critical = 5
$ErrorActionPreference = 'stop'
$EmailTo = "ops-team@example.com"
$EmailCC = "ops-team@example.com"
$EmailFrom = "health-report@example.com"
$EmailSubject = "Server Health Report - $DateStamp"
$EmailAttachment = "Yes"
$SMTPServer = "smtp.example.com"
$OverviewOption = "Yes"

# ==============================
# CSS (minimal, Outlook-safe)
# ==============================
$Css = @"
<style>
body{font-family:'Segoe UI',Arial,sans-serif;font-size:13px;color:#3a4753;background:#f4f6f8;margin:0;padding:14px}
.p-g{background:$BGColorGood;color:#fff;font-weight:bold;font-size:12px;padding:3px 12px;display:inline-block}
.p-w{background:$BGColorWarn;color:#fff;font-weight:bold;font-size:12px;padding:3px 12px;display:inline-block}
.p-r{background:$BGColorCrit;color:#fff;font-weight:bold;font-size:12px;padding:3px 12px;display:inline-block}
.d-g{background:$BGColorGood;color:#fff;font-weight:bold;padding:3px 10px;display:inline-block}
.d-w{background:$BGColorWarn;color:#fff;font-weight:bold;padding:3px 10px;display:inline-block}
.d-r{background:$BGColorCrit;color:#fff;font-weight:bold;padding:3px 10px;display:inline-block}
</style>
"@



<#=============================
Do not edit below this section
=============================#>
# Clear screen then show progress
Clear
Write-Host "Creating report..." -Foreground Yellow

# Create output files and nullify display output
New-Item -ItemType file $ReportFileName -Force > $null
New-Item -ItemType file $ReportFileOverview -Force > $null
New-Item -ItemType file $ReportFileStats -Force > $null

$TXOverViewFile = Join-Path $ScriptPath "RemoteSite_Overview.html"
$TXDetailFile = Join-Path $ScriptPath "RemoteSite_Status.html"
$TXReportAvailable = $true
$TXReportWarning = @()

if (-not (Test-Path $TXOverViewFile)) {
	$TXReportAvailable = $false
	$TXReportWarning += "Remote site overview report is missing: $TXOverViewFile"
}
if (-not (Test-Path $TXDetailFile)) {
	$TXReportAvailable = $false
	$TXReportWarning += "Remote site status report is missing: $TXDetailFile"
}

if ($TXReportAvailable) {
	$TXReportAge = (Get-Date) - (Get-Item $TXOverViewFile).LastWriteTime
	if ($TXReportAge -gt (New-TimeSpan -Hours 24)) {
		$TXReportAvailable = $false
		$TXReportWarning += "Remote site reports are stale: last updated $($TXReportAge.ToString()) ago"
	}
}

if ($TXReportAvailable) {
	$TXOverView = Get-Content $TXOverViewFile
	$TXDetail = Get-Content $TXDetailFile
} else {
	$TXOverView = @()
	$TXDetail = @()
}

#=============================
# Main Report Header
#=============================
Add-Content $ReportFileName "<!DOCTYPE html>"
Add-Content $ReportFileName "<html xmlns='http://www.w3.org/1999/xhtml'>"
Add-Content $ReportFileName "<head>"
Add-Content $ReportFileName "<meta http-equiv='Content-Type' content='text/html; charset=UTF-8'>"
Add-Content $ReportFileName "<title>$ReportTitle</title>"
Add-Content $ReportFileName $Css
Add-Content $ReportFileName "</head>"
Add-Content $ReportFileName "<body style=`"font-family:'Segoe UI',Arial,sans-serif;font-size:13px;color:#3a4753;background:#f4f6f8;margin:0;padding:14px;`">"
Add-Content $ReportFileName "<a id='Top' name='Top'></a>"
Add-Content $ReportFileName "<table width='100%' cellpadding='0' cellspacing='0' border='0' style='background:#4a6a8a;margin-bottom:12px'>"
Add-Content $ReportFileName "<tr><td align='center' style='padding:18px 18px'>"
Add-Content $ReportFileName "<h1 style='color:#fff;font-size:22px;margin:0 0 6px 0;font-weight:600'>$ReportTitle</h1>"
Add-Content $ReportFileName "<div style='color:#d3dee9;font-size:13px;margin-bottom:12px'>$DateStamp</div>"  
Add-Content $ReportFileName "<div style='color:#fff;font-size:12px;background:rgba(255,255,255,.15);padding:10px 16px;display:inline-block;margin-bottom:12px'>"
Add-Content $ReportFileName "<strong>Thresholds:</strong> RAM &lt; $RAMFree% free =&gt; <span style='color:#ffb4ab;font-weight:bold'>RED</span> &nbsp;|&nbsp; Uptime &gt; $UptimeDayMax days =&gt; <span style='color:#ffb4ab;font-weight:bold'>RED</span> &nbsp;|&nbsp; Disk thresholds below"
Add-Content $ReportFileName "</div>"
Add-Content $ReportFileName "<table width='100%' cellpadding='0' cellspacing='0' border='0'><tr><td align='center'>"
Add-Content $ReportFileName "<table cellpadding='0' cellspacing='0' border='0'><tr>"
Add-Content $ReportFileName "<td style='padding:8px 20px;background:$BGColorGood;color:#fff;font-weight:bold;font-size:13px;text-align:center'>Disk Free &gt; $Warning%</td>"  
Add-Content $ReportFileName "<td width='12'></td>"  
Add-Content $ReportFileName "<td style='padding:8px 20px;background:$BGColorWarn;color:#fff;font-weight:bold;font-size:13px;text-align:center'>Disk Free $Critical%-$Warning%</td>"  
Add-Content $ReportFileName "<td width='12'></td>" 
Add-Content $ReportFileName "<td style='padding:8px 20px;background:$BGColorCrit;color:#fff;font-weight:bold;font-size:13px;text-align:center'>Disk Free &lt; $Critical%</td>"
Add-Content $ReportFileName "</tr></table></td></tr></table>"
Add-Content $ReportFileName "</td></tr></table>"



#=============================
# Server Report Header
#=============================
Add-Content $ReportFileStats $Css
Add-Content $ReportFileStats "<table width='100%' cellpadding='0' cellspacing='0' border='0' style='background:#eef2f6;border:1px solid #e1e7ed;margin-bottom:12px'>"
Add-Content $ReportFileStats "<tr><td style='padding:12px 18px'>"
Add-Content $ReportFileStats "<table width='100%' cellpadding='0' cellspacing='0' border='0' style='margin-bottom:8px'><tr><td style='padding:0 0 6px 0;color:#4a6a8a;font-size:18px;font-weight:bold'>Per-Server Reports</td></tr>"
Add-Content $ReportFileStats "<tr><td height='2' bgcolor='#4a6a8a' style='background:#4a6a8a;font-size:0;line-height:0'>&#160;</td></tr></table>"
Add-Content $ReportFileStats "</td></tr></table>"

#=============================
# Overview Header
#=============================
Add-Content $ReportFileOverview $Css
Add-Content $ReportFileOverview "<table width='100%' cellpadding='0' cellspacing='0' border='0' style='background:#ffffff;margin-bottom:12px;border:1px solid #e1e7ed'>"
Add-Content $ReportFileOverview "<tr><td style='padding:12px 18px'>"
Add-Content $ReportFileOverview "<h2 style='color:#4a6a8a;font-size:16px;margin:0 0 4px 0'>Overview</h2>"
Add-Content $ReportFileOverview "<div style='color:#778592;font-size:12px;margin-bottom:8px'>Servers with warning/critical items. Click a server name to jump to its section.</div>"
Add-Content $ReportFileOverview "<table width='100%' cellpadding='0' cellspacing='0' border='0' style='border-bottom:1px solid #e1e7ed'>"

if (-not $TXReportAvailable) {
	$global:Alerts++
	Add-Content $ReportFileOverview "<tr><td colspan='2' style='padding:6px 10px;background:#fdf1ef;border-bottom:1px solid #e1e7ed'><span class='p-r'>Remote site report unavailable</span>"
	foreach ($warning in $TXReportWarning) {
		Add-Content $ReportFileOverview "<br><span style='font-size:12px;color:#bf4438'>$warning</span>"
	}
	Add-Content $ReportFileOverview "</td></tr>"
}

If((Get-ChildItem "D:\PI\SAPInterface\PIE").Length -gt 0){ ### check if the PI-SAP interface folder is not empty which means SAP batch job failed to run
    Add-Content $ReportFileOverview "<tr><td colspan='2' style='padding:6px 10px;background:#fdf1ef;border-bottom:1px solid #e1e7ed'><span class='p-r'>D:\PI\SAPInterface\PIE is NOT empty, check PI-SAP interface</span></td></tr>"
}

#Add-Content $ReportFileOverview "<table width='75%' align='center'>"

$PIBackuplog = Get-ChildItem "D:\PI\Backup"|where{!$_.PSIsContainer -and $_.CreationTime -gt $(get-date).Date}

if($PIBackuplog.Extension -eq '.ERROR'){
    $PIBackupStat = ($PIBackuplog|get-content |select -last 4)[0]
    
    Add-Content $ReportFileOverview "<tr><td colspan='2' style='padding:6px 10px;background:#fdf1ef;border-bottom:1px solid #e1e7ed'><span class='p-r'>"
    Add-Content $ReportFileOverview "$PIBackupStat"
    Add-Content $ReportFileOverview "</span></td></tr>"
    }else{
    $PIBackupStat = ($PIBackuplog|get-content | select -last 4)[1]

    Add-Content $ReportFileOverview "<tr><td colspan='2' style='padding:6px 10px;border-bottom:1px solid #e1e7ed'><span class='p-g'>"
    Add-Content $ReportFileOverview "$PIBackupStat"
    Add-Content $ReportFileOverview "</span></td></tr>"
    }

#region NTP monitor --add on 2026.11.17 to compare NTP time sync
$ntpSvr1 = "ntp1.example.com"
$ntpSvr2 = "ntp2.example.com"

$result1 = w32tm /monitor /computers:$ntpSvr1,$ntpSvr2 /threads:2 /ipprotocol:4 /nowarn

$result2 = $result1|sls -Pattern ':123','offset' -SimpleMatch
$str1 = '{0,-35}{1}' -f $result2[0],$result2[1] 
$str2 = '{0,-35}{1}' -f $result2[2],$result2[3]

Add-Content $ReportFileOverview "<tr><td colspan='2' style='padding:6px 10px;color:#778592;font-size:12px;border-bottom:1px solid #e1e7ed'>"
Add-Content $ReportFileOverview "Time Server Monitor:<br>NTP1: $str1<br>NTP2:&nbsp; $str2"
Add-Content $ReportFileOverview "</td></tr>"

#endregion NTP Monitor --add on 2026.11.17

#===============================
# Function to write Table Header
#===============================
Function writeTableHeader
{
	param($fileName)
	Add-Content $fileName "<thead><tr>"
	Add-Content $fileName "<th style='background:$BGColorTbl;color:#4a6a8a;padding:6px 10px;text-align:center;font-weight:bold;font-size:12px;border-bottom:2px solid #d2dce5'>Drive</th>"
	Add-Content $fileName "<th style='background:$BGColorTbl;color:#4a6a8a;padding:6px 10px;text-align:center;font-weight:bold;font-size:12px;border-bottom:2px solid #d2dce5'>Label</th>"
	Add-Content $fileName "<th style='background:$BGColorTbl;color:#4a6a8a;padding:6px 10px;text-align:center;font-weight:bold;font-size:12px;border-bottom:2px solid #d2dce5'>Total (GB)</th>"
	Add-Content $fileName "<th style='background:$BGColorTbl;color:#4a6a8a;padding:6px 10px;text-align:center;font-weight:bold;font-size:12px;border-bottom:2px solid #d2dce5'>Used (GB)</th>"
	Add-Content $fileName "<th style='background:$BGColorTbl;color:#4a6a8a;padding:6px 10px;text-align:center;font-weight:bold;font-size:12px;border-bottom:2px solid #d2dce5'>Free (GB)</th>"
	Add-Content $fileName "<th style='background:$BGColorTbl;color:#4a6a8a;padding:6px 10px;text-align:center;font-weight:bold;font-size:12px;border-bottom:2px solid #d2dce5'>Free %</th>"
	Add-Content $fileName "</tr></thead>"
}


#==================================
# Function to write Disk info
#==================================
Function writeDiskInfo
{
	param(
			$ServerName
			,$FileName1
			,$FileName2
			,$devId
			,$volName
			,$frSpace
			,$totSpace
		)
	$totSpace 	= [Math]::Round(($totSpace/1073741824),2)
	$frSpace 	= [Math]::Round(($frSpace/1073741824),2)
	$usedSpace 	= $totSpace - $frspace
	$usedSpace 	= [Math]::Round($usedSpace,2)
	$freePercent 	= ($frspace/$totSpace)*100
	$freePercent 	= [Math]::Round($freePercent,0)
	Add-Content $FileName1 "<tr>"
	Add-Content $FileName1 "<td style='padding:6px 10px;text-align:center;border-bottom:1px solid #e1e7ed'><strong>$devid</strong></td>"
	Add-Content $FileName1 "<td style='padding:6px 10px;text-align:center;border-bottom:1px solid #e1e7ed'>$volName</td>"
	Add-Content $FileName1 "<td style='padding:6px 10px;text-align:center;border-bottom:1px solid #e1e7ed'>$totSpace</td>"
	Add-Content $FileName1 "<td style='padding:6px 10px;text-align:center;border-bottom:1px solid #e1e7ed'>$usedSpace</td>"
	Add-Content $FileName1 "<td style='padding:6px 10px;text-align:center;border-bottom:1px solid #e1e7ed'>$frSpace</td>"

	if ($freePercent -gt $Warning)
	{
	#Green for Good
		Add-Content $FileName1 "<td style='padding:6px 10px;text-align:center;border-bottom:1px solid #e1e7ed'><span class='d-g'>$freePercent%</span></td>"
		Add-Content $FileName1 "</tr>"
	}
	elseif ($freePercent -le $Critical)
	{
	#Red for Critical
		Add-Content $FileName1 "<td style='padding:6px 10px;text-align:center;border-bottom:1px solid #e1e7ed'><span class='d-r'>$freePercent%</span></td>"
		Add-Content $FileName1 "</tr>"
		Add-Content $FileName2 "<tr><td style='padding:6px 10px;width:200px'><a href='#$ServerName' style='font-weight:bold;color:#4a6a8a;text-decoration:none'>$ServerName</a></td><td style='padding:6px 10px'><span class='p-r'>$devid = $freePercent% free</span></td></tr>"
                $global:Alerts++
	}
	else
	{
	#Yellow for Warning
		Add-Content $FileName1 "<td style='padding:6px 10px;text-align:center;border-bottom:1px solid #e1e7ed'><span class='d-w'>$freePercent%</span></td>"
		Add-Content $FileName1 "</tr>"
		Add-Content $FileName2 "<tr><td style='padding:6px 10px;width:200px'><a href='#$ServerName' style='font-weight:bold;color:#4a6a8a;text-decoration:none'>$ServerName</a></td><td style='padding:6px 10px'><span class='p-w'>$devid = $freePercent% free</span></td></tr>"
                $global:Alerts++
	}
}

<#=============================
Main
=============================#>
Write-Host "Collecting data for servers in list..."
ForEach ($Server in $Serverlist)
{
$ServerName = $($Server.Server)
$ServerDesc = $($Server.Description)
	try {
		Write-Host "Total Alerts: $global:Alerts"
		Write-Host "`nServer Name: $ServerName, $ServerDesc" -Foreground Green
		$ServerOS = (Get-WmiObject Win32_OperatingSystem -ComputerName $ServerName -ErrorAction Stop).caption
		if ($ServerOS -match "2016") { $FontColorOS = "#bf4438" } else { $FontColorOS = "#4a6a8a" }
		$CPUs = (Get-WMIObject Win32_ComputerSystem -Computername $ServerName -ErrorAction Stop).numberofprocessors
                $CPUavg = Get-WmiObject win32_processor -ComputerName $ServerName -ErrorAction SilentlyContinue | Measure-Object -Property LoadPercentage -Average
                $CPUavg = $CPUavg.Average
                if ($null -eq $CPUavg) { $CPUavg = "N/A" }
		Get-WMIObject -computername $ServerName -class win32_processor -ErrorAction Stop | ForEach {$TotalCores = $TotalCores + $_.numberofcores}
		$ComputerSystem = Get-WmiObject -ComputerName $ServerName -Class Win32_operatingsystem -Property CSName, TotalVisibleMemorySize, FreePhysicalMemory -ErrorAction Stop
		$BootTime = (Get-WmiObject win32_operatingSystem -computer $ServerName -ErrorAction Stop).lastbootuptime
		}
	catch {
		Write-Host "ERROR collecting data for $ServerName " -ForegroundColor Yellow
		$_.Exception
		"Continuing..."
		Add-Content $ReportFileStats "<table width='100%' cellpadding='0' cellspacing='0' border='0' style='background:#fdf1ef;border:2px solid $BGColorCrit;margin-bottom:0'>"
		Add-Content $ReportFileStats "<tr><td align='center' style='padding:20px'>"
		Add-Content $ReportFileStats "<a id='$ServerName' name='$ServerName'></a>"
		Add-Content $ReportFileStats "<div style='font-size:16px;font-weight:bold;color:#4a6a8a;margin-bottom:4px'>$ServerName</div>"
		Add-Content $ReportFileStats "<div style='color:#778592;margin-bottom:4px'>$ServerDesc</div>"
		Add-Content $ReportFileStats "<div style='color:$BGColorCrit;font-weight:bold;font-size:14px'>[!!] Communication Error</div>"
		Add-Content $ReportFileStats "</td></tr></table>"
		Add-Content $ReportFileStats "<table width='100%' cellpadding='0' cellspacing='0' border='0'><tr><td height='16' style='font-size:0;line-height:0'>&#160;</td></tr></table>"
		Add-Content $ReportFileOverview "<tr><td style='padding:6px 10px;width:200px'><a href='#$ServerName' style='font-weight:bold;color:#4a6a8a;text-decoration:none'>$ServerName</a></td><td style='padding:6px 10px'><span class='p-r'>Communication Error</span></td></tr>"
                $global:Alerts++

		Continue
		}

	Add-Content $ReportFileStats "</table><br>"

#==================================
# CPU Info
#==================================
$TotalCores = 0 
Get-WMIObject -computername $ServerName -class win32_processor -ErrorAction SilentlyContinue | ForEach {$TotalCores = $TotalCores + $_.numberofcores}

#==================================
# RAM Info
#==================================
$MachineName = $ComputerSystem.CSName
$FreePhysicalMemory = ($ComputerSystem.FreePhysicalMemory) / (1mb)
$TotalVisibleMemorySize = ($ComputerSystem.TotalVisibleMemorySize) / (1mb)
$TotalVisibleMemorySizeR = “{0:N2}” -f $TotalVisibleMemorySize
$TotalFreeMemPerc = ($FreePhysicalMemory/$TotalVisibleMemorySize)*100
$TotalFreeMemPercR = “{0:N2}” -f $TotalFreeMemPerc
If ($TotalCores -eq 1)
	{$CPUSpecs = "CPU: $CPUs with 1 core, Avg Load %: $CPUavg"}
else
	{$CPUSpecs = "CPU: $CPUs with $TotalCores cores, Avg Load %: $CPUavg"}
$RAMSpecs = "RAM: $TotalVisibleMemorySizeR GB with $TotalFreeMemPercR% free"

#==================================
# Uptime
#==================================
$BootTime = [System.Management.ManagementDateTimeconverter]::ToDateTime($BootTime)
$Now = Get-Date
$span = New-TimeSpan $BootTime $Now 
	$Days	 = $span.days
	$Hours   = $span.hours
	$Minutes = $span.minutes 
	$Seconds = $span.seconds

#Remove plurals if the value = 1
	If ($Days -eq 1)
		{$Day = "1 day "}
	else
		{$Day = "$Days days "}

	If ($Hours -eq 1)
		{$Hr = "1 hr "}
	else
		{$Hr = "$Hours hrs "}

	If ($Minutes -eq 1)
		{$Min = "1 min "}
	else
		{$Min = "$Minutes mins "}

	If ($Seconds -eq 1)
		{$Sec = "1 sec"}
	else
		{$Sec = "$Seconds secs"}

$Uptime = $Day + $Hr + $Min + $Sec
$ServerUptime = "UPTIME: " + $Uptime

#Set FONT color for health stats visual alerts
#% of free RAM
IF ($TotalFreeMemPerc -le $RAMFree)
	{
		$FontColorRAM=$BGColorCrit
		Add-Content $ReportFileOverview "<tr><td style='padding:6px 10px;width:200px'><a href='#$ServerName' style='font-weight:bold;color:#4a6a8a;text-decoration:none'>$ServerName</a></td><td style='padding:6px 10px'><span class='p-r'>RAM Free = $TotalFreeMemPercR%</span></td></tr>"
                $global:Alerts++
	}
	Else
	{
		$FontColorRAM=$BGColorGood
	}

#UPTime days
IF ($Days -gt $UptimeDayMax)
	{
		$FontColorUp=$BGColorCrit
		Add-Content $ReportFileOverview "<tr><td style='padding:6px 10px;width:200px'><a href='#$ServerName' style='font-weight:bold;color:#4a6a8a;text-decoration:none'>$ServerName</a></td><td style='padding:6px 10px'><span class='p-r'>Uptime = $Days days</span></td></tr>"
                $global:Alerts++
	}
	Else
	{
		$FontColorUp=$BGColorGood
	}

if ($FontColorRAM -eq $BGColorCrit) { $RamCls = "p-r" } else { $RamCls = "p-g" }
if ($FontColorUp -eq $BGColorCrit) { $UpCls = "p-r" } else { $UpCls = "p-g" }
Add-Content $ReportFileStats "<table width='100%' cellpadding='0' cellspacing='0' border='0' style='background:#ffffff;margin-bottom:0;border:1px solid #e1e7ed'>"
Add-Content $ReportFileStats "<tr><td style='padding:10px 16px;border-bottom:2px solid #e1e7ed' colspan='2'>"
Add-Content $ReportFileStats "<a id='$ServerName' name='$ServerName'></a>"
Add-Content $ReportFileStats "<h3 style='color:#4a6a8a;font-size:15px;margin:0 0 2px 0'>$ServerName</h3>"
Add-Content $ReportFileStats "<table width='100%' cellpadding='0' cellspacing='0' border='0' style='margin:4px 0 6px 0'><tr><td height='2' bgcolor='#4a6a8a' style='background:#4a6a8a;font-size:0;line-height:0'>&#160;</td></tr></table>"
Add-Content $ReportFileStats "<div style='color:#778592;font-size:12px'>$ServerDesc</div>"
Add-Content $ReportFileStats "<div style='font-size:11px;color:$FontColorOS'>$ServerOS</div>"
Add-Content $ReportFileStats "</td></tr>"
Add-Content $ReportFileStats "<tr><td style='padding:5px 16px;border-bottom:2px solid #e1e7ed' colspan='2'>"
Add-Content $ReportFileStats "<span class='p-g'>$CPUSpecs</span>"
Add-Content $ReportFileStats "<span class='$RamCls'>$RAMSpecs</span>"
Add-Content $ReportFileStats "<span class='$UpCls'>$ServerUptime</span>"
Add-Content $ReportFileStats "</td></tr>"

#==================================
# Patching info
#==================================
#$PatchingInfo = get-hotfix -ComputerName $ServerName |sort InstalledOn -Descending|select HotFixID, Description, InstalledOn | select -First 1|ConvertTo-Html

$HotFixInfo = Get-HotFix -ComputerName $ServerName -ErrorAction SilentlyContinue | Sort-Object InstalledOn -Descending | Select-Object HotFixID, Description, InstalledOn -First 1

$PatchingInfo = Get-WmiObject -Class win32_reliabilityRecords -ComputerName $ServerName -ErrorAction SilentlyContinue |`
Where-Object {$_.ProductName -like "*Cumulative Update for Windows Server*"} |`
Sort-Object -Descending timegenerated |`
Select-Object ProductName, @{LABEL = “DateTime”;EXPRESSION = {$_.ConvertToDateTime($_.timegenerated)}} |`
Select-Object -First 1 #|ConvertTo-html #-Head "<style> {border: 0px} </style>"

if ($null -eq $PatchingInfo) {
    $PatchName = $HotFixInfo.HotFixID
    $PatchTime = $HotFixInfo.InstalledOn
} else {
    $PatchName = $PatchingInfo.ProductName
    $PatchTime = $PatchingInfo.DateTime
}
if ($null -eq $PatchName) { $PatchName = "N/A" }
if ($null -eq $PatchTime) { $PatchTime = "N/A" }

### adding patching info
Add-Content $ReportFileStats "<tr><td colspan='2' style='padding:6px 16px;background:$BGColorTbl'><span style='font-weight:bold;color:#4a6a8a;font-size:12px'>LAST PATCHING:</span> &nbsp; <span style='font-size:12px;color:#778592'><strong>$PatchName</strong></span> &nbsp; <span style='font-size:12px;color:#778592'>$PatchTime</span></td></tr>"
#Add-Content $ReportFileStats "<tr width='100%' align='center'><font face='Arial' color='#003399' size='2'><strong>Last Patching Information</strong></font>"
#if($PatchName -eq $null){$PatchName = "N/A"$PatchTime = "N/A"}
Add-Content $ReportFileStats "<tr><td colspan='2' style='padding:8px 16px'>"
Add-Content $ReportFileStats "<table width='100%' cellpadding='0' cellspacing='0' border='0' style='font-size:13px'>"
#Add-Content $ReportFileStats "</font>"
#Add-Content $ReportFileStats " </td>"
### Finishing patching info

writeTableHeader $ReportFileStats
Add-Content $ReportFileStats "<tbody>"

#Begin Server Disk tables
$dp = Get-WmiObject -Class Win32_LogicalDisk -Filter "DriveType=3" -Computer $ServerName -ErrorAction SilentlyContinue
ForEach ($item in $dp)
	{
		Write-Host  $ServerName $item.DeviceID  $item.VolumeName $item.FreeSpace $item.Size
		writeDiskInfo $ServerName $ReportFileStats $ReportFileOverview $item.DeviceID $item.VolumeName $item.FreeSpace $item.Size
	}
Add-Content $ReportFileStats "</tbody></table></td></tr></table>"
Add-Content $ReportFileStats "<table width='100%' cellpadding='0' cellspacing='0' border='0'><tr><td height='16' style='font-size:0;line-height:0'>&#160;</td></tr></table>"
}

Write-Host "Adding remote site report..." -Foreground Yellow

if($TXOverView.Length -gt 0){Add-Content $ReportFileOverview $TXOverView }
if($TXDetail.Length -gt 0){Add-Content $ReportFileStats $TXDetail}

Write-Host "Finishing report..." -Foreground Yellow

Write-Host "Total Alerts: $global:Alerts"
If ($global:Alerts -eq 0) {
	Write-Host "Adding content to $ReportFileOverview"
	Add-Content $ReportFileOverview "<tr><td colspan='2' align='center' style='padding:12px;color:$BGColorGood;font-size:15px;font-weight:bold'>[OK] No known Server Health issues at this time.</td></tr>"
}

Add-Content $ReportFileStats "</body></html>"
Add-Content $ReportFileStats "<table width='100%' cellpadding='0' cellspacing='0' border='0' style='margin:16px 0'><tr><td align='center'><a href='#Top' style='display:inline-block;padding:5px 16px;background:#4a6a8a;color:#fff;text-decoration:none;font-size:13px;font-weight:bold'>^ Top of Report</a></td></tr></table>"
Add-Content $ReportFileOverview "</table>"
Add-Content $ReportFileOverview "</td></tr></table>"
Write-Host

#==================================
# Merge Reports
#==================================
If ($OverviewOption -eq "Yes") {
	Get-Content $ReportFileOverview,$ReportFileStats | Add-Content $ReportFileName
} ELSE {
	Get-Content $ReportFileStats | Add-Content $ReportFileName
}

#==================================
# Send Email
#==================================
$BodyReport = Get-Content "$ReportFileName" -Raw
If ($EmailAttachment -eq "Yes") {
$EmailOptions = @{
From = $EmailFrom
To = $EmailTo
CC = $EmailCC
Subject = $EmailSubject
BodyAsHtml = $true
Body = $BodyReport
Attachment = $ReportFileName
SMTPServer = $SMTPServer
}
} ELSE {
$EmailOptions = @{
From = $EmailFrom
To = $EmailTo
CC = $EmailCC
Subject = $EmailSubject
BodyAsHtml = $true
Body = $BodyReport
SMTPServer = $SMTPServer 
}
}

Send-MailMessage @EmailOptions

Write-Host "End of script."