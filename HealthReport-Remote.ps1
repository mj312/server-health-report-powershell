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

#RemoteSite

<#==============================
Edit these with your preferences
==============================#>
$DateStamp = (Get-Date -Format D)
$ServerListFile = Join-Path $ScriptPath "ServerList.csv"
if (-not (Test-Path $ServerListFile)) { throw "Server list not found: $ServerListFile" }
$ServerList = Import-CSV $ServerListFile –Header Server, Description
$ReportFileName = "$ScriptPath\RemoteSite.html"
$ReportFileOverview = "$ScriptPath\RemoteSite_Overview.html"
$ReportFileStats = "$ScriptPath\RemoteSite_Status.html"
$ReportTitle = "PIN Server Health Report"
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
$EmailFrom = "health-report@example.com"
$EmailSubject = "Remote Site Health Report - $DateStamp"
$EmailAttachment = "Yes"
$SMTPServer = "smtp.example.com"
$OverviewOption = "Yes"



<#=============================
Do not edit below this section
=============================#>
# Clear screen then show progress
Clear
Write-Host "Creating report..." -Foreground Yellow

# Create output files and nullify display output
#New-Item -ItemType file $ReportFileName -Force > $null
New-Item -ItemType file $ReportFileOverview -Force > $null
New-Item -ItemType file $ReportFileStats -Force > $null
<#
#=============================
# Main Report Header
#=============================
Add-Content $ReportFileName "<html>"
Add-Content $ReportFileName "<head>"
Add-Content $ReportFileName "<meta http-equiv='Content-Type' content='text/html; charset=iso-8859-1'>"
Add-Content $ReportFileName "<title>$ReportTitle</title>"
Add-Content $ReportFileName '<STYLE TYPE="text/css">'
Add-Content $ReportFileName "td {"
Add-Content $ReportFileName "font-family: Verdana, Geneva, Arial, Helvetica, sans-serif;"
Add-Content $ReportFileName "font-size: 11px;"
Add-Content $ReportFileName "border-top: 1px solid #999999;"
Add-Content $ReportFileName "border-right: 1px solid #999999;"
Add-Content $ReportFileName "border-bottom: 1px solid #999999;"
Add-Content $ReportFileName "border-left: 1px solid #999999;"
Add-Content $ReportFileName "padding-top: 0px;"
Add-Content $ReportFileName "padding-right: 0px;"
Add-Content $ReportFileName "padding-bottom: 0px;"
Add-Content $ReportFileName "padding-left: 0px;"
Add-Content $ReportFileName "}"
Add-Content $ReportFileName "body {"
Add-Content $ReportFileName "margin-left: 5px;"
Add-Content $ReportFileName "margin-top: 5px;"
Add-Content $ReportFileName "margin-right: 0px;"
Add-Content $ReportFileName "margin-bottom: 10px;"
Add-Content $ReportFileName "table {"
Add-Content $ReportFileName "border: thin solid #000000;"
Add-Content $ReportFileName "}"
Add-Content $ReportFileName "</style>"
Add-Content $ReportFileName "</head><body>"
Add-Content $ReportFileName "<table width='75%' align=`center`>"
Add-Content $ReportFileName "<tr bgcolor=$BGColorTbl>"
Add-Content $ReportFileName "<td colspan='7' height='25' align='center'>"
Add-Content $ReportFileName "<font face='Arial' color='#003399' size='4'><a id='Top' name='Top'><strong>$ReportTitle<br/></strong></a></font>"
Add-Content $ReportFileName "<font face='Arial' color='#003399' size='2'>$DateStamp</font><br><br>"  
Add-Content $ReportFileName "<strong>Thresholds: </strong>Server Uptime: $UptimeDayMax days.<br/>RAM will be in <FONT color=$BGColorCrit><strong>RED</strong></FONT> if free % is less than $RAMFree. UPTIME will be in <FONT color=$BGColorCrit><strong>RED</strong></FONT> if greater than $UptimeDayMax days.<br/> Disk space thresholds as below</FONT>"
Add-Content $ReportFileName "</td></tr></table>"
Add-content $ReportFileName "<table width='60%' align=`center`>"  
Add-Content $ReportFileName "<tr>"  
Add-Content $ReportFileName "<td width='20%' bgcolor=$BGColorGood align='center'><strong>Disk Space > $Warning% Free</strong></td>"  
Add-Content $ReportFileName "<td width='20%' bgcolor=$BGColorWarn align='center'><strong>Disk Space $Critical-$Warning% Free</strong></td>" 
Add-Content $ReportFileName "<td width='20%' bgcolor=$BGColorCrit align='center'><strong>Disk Space < $Critical% Free</strong></td>"
Add-Content $ReportFileName "</tr></table>"



#=============================
# Server Report Header
#=============================
Add-Content $ReportFileStats '<STYLE TYPE="text/css">'
Add-Content $ReportFileStats "td {"
Add-Content $ReportFileStats "font-family: Arial;"
Add-Content $ReportFileStats "font-size: 11px;"
Add-Content $ReportFileStats "border-top: 1px solid #999999;"
Add-Content $ReportFileStats "border-right: 1px solid #999999;"
Add-Content $ReportFileStats "border-bottom: 1px solid #999999;"
Add-Content $ReportFileStats "border-left: 1px solid #999999;"
Add-Content $ReportFileStats "padding-top: 0px;"
Add-Content $ReportFileStats "padding-right: 0px;"
Add-Content $ReportFileStats "padding-bottom: 0px;"
Add-Content $ReportFileStats "padding-left: 0px;"
Add-Content $ReportFileStats "}"
Add-Content $ReportFileStats "body {"
Add-Content $ReportFileStats "margin-left: 5px;"
Add-Content $ReportFileStats "margin-top: 5px;"
Add-Content $ReportFileStats "margin-right: 0px;"
Add-Content $ReportFileStats "margin-bottom: 10px;"
Add-Content $ReportFileStats "table {"
Add-Content $ReportFileStats "border: thin solid #000000;"
Add-Content $ReportFileStats "}"
Add-Content $ReportFileStats "</style>"

#=============================
# Overview Header
#=============================
Add-Content $ReportFileOverview '<STYLE TYPE="text/css">'
Add-Content $ReportFileOverview "td {"
Add-Content $ReportFileOverview "font-family: Arial;"
Add-Content $ReportFileOverview "font-size: 11px;"
Add-Content $ReportFileOverview "border-top: 1px solid #999999;"
Add-Content $ReportFileOverview "border-right: 1px solid #999999;"
Add-Content $ReportFileOverview "border-bottom: 1px solid #999999;"
Add-Content $ReportFileOverview "border-left: 1px solid #999999;"
Add-Content $ReportFileOverview "padding-top: 0px;"
Add-Content $ReportFileOverview "padding-right: 0px;"
Add-Content $ReportFileOverview "padding-bottom: 0px;"
Add-Content $ReportFileOverview "padding-left: 0px;"
Add-Content $ReportFileOverview "}"

Add-Content $ReportFileOverview @"
.wt {
    color: #fff;
    font-weight: 700;
}
"@

Add-Content $ReportFileOverview "body {"
Add-Content $ReportFileOverview "margin-left: 5px;"
Add-Content $ReportFileOverview "margin-top: 5px;"
Add-Content $ReportFileOverview "margin-right: 0px;"
Add-Content $ReportFileOverview "margin-bottom: 10px;"
Add-Content $ReportFileOverview "table {"
Add-Content $ReportFileOverview "border: thin solid #000000;"
Add-Content $ReportFileOverview "}"
Add-Content $ReportFileOverview "</style>"
Add-Content $ReportFileOverview "<br><table width='75%' align=`center`>"
Add-Content $ReportFileOverview "<tr bgcolor=$BGColorTbl>"
Add-Content $ReportFileOverview "<td colspan='7' height='25' align='center'>"
Add-Content $ReportFileOverview "<font face='Arial' color='#003399' size='4'><strong>Overview<br/></strong></font>"
Add-Content $ReportFileOverview "<font face='Arial' color='#003399' size='2'>The following servers have an item that is either at a warning or critical state.<br>Click on a server name to be taken to that section.</font><br>"
Add-Content $ReportFileOverview "<font face='Arial' color='#003399' size='2'>Press the [Top of Report] key to return to this section.</font><br>"
Add-Content $ReportFileOverview "</td></tr></table>"
#>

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

Write-Host "Finishing report..." -Foreground Yellow

Write-Host "Total Alerts: $global:Alerts"

<#
#==================================
# Merge Reports
#==================================
If ($OverviewOption -eq "Yes") {
	Get-Content $ReportFileOverview,$ReportFileStats | Add-Content $ReportFileName
} ELSE {
	Get-Content $ReportFileStats | Add-Content $ReportFileName
}
#>

<#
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
#>

$SftpClient = "C:\Program Files (x86)\Bitvise SSH Client\sftpc.exe"
$SftpProfile = Join-Path $ScriptPath "sftp-profile.tlp"
$SftpCommandFile = Join-Path $ScriptPath "sftpCommand.txt"

if (-not (Test-Path $SftpClient)) { throw "SFTP client not found: $SftpClient" }
if (-not (Test-Path $SftpProfile)) { throw "SFTP profile not found: $SftpProfile" }
if (-not (Test-Path $SftpCommandFile)) { throw "SFTP command file not found: $SftpCommandFile" }

& $SftpClient -profile="$SftpProfile" -cmdfile="$SftpCommandFile"
if ($LASTEXITCODE -ne 0) {
	throw "SFTP upload failed with exit code $LASTEXITCODE"
}

Write-Host "End of script."