Function Get-Logdata {
    <#
    .SYNOPSIS
    Parses Cisco log files and extracts structured network information.

    .DESCRIPTION
    Get-LogData processes one or more Cisco log files supplied via the pipeline
    or via the Logfiles parameter. It extracts key network information including
    host details, switch information, spanning tree configuration, VLAN data,
    interface details, and CDP neighbor relationships.

    Extracted datasets are exported to individual CSV files. Where supported,
    the data is also consolidated into a single Excel workbook to simplify
    analysis and reporting.

    This function is designed to work with log files generated from Cisco devices.

    .PARAMETER Logfiles
    One or more log files to process. This parameter accepts System.IO.FileInfo
    objects and supports pipeline input (for example, from Get-ChildItem).

    The files must be valid Cisco log outputs in text format.

    .INPUTS
    System.IO.FileInfo

    File objects can be piped to this function.

    .OUTPUTS
    None

    This function does not emit objects to the pipeline. Output is written to CSV
    files and, optionally, an Excel workbook.

    .EXAMPLE
    Get-ChildItem C:\Temp\Logs*.txt | Get-LogData

    Processes all .txt files in the specified folder and extracts network data
    into CSV files and a compiled Excel workbook (if supported).

    .EXAMPLE
    Get-LogData -Logfiles (Get-ChildItem C:\Logs*.txt)

    Processes log files by passing them via the Logfiles parameter instead of
    using the pipeline.

    .NOTES
    Author: Gus Scott-Exley
    Organisation: Kubus
    Created: April 2026

    This function expects Cisco-formatted log files. Unexpected formats may result
    in incomplete or inaccurate data extraction.

    Ensure appropriate permissions are available for writing CSV and Excel output files.

    REQUIREMENTS:
    Exporting to Excel requires the ImportExcel PowerShell module. This function
    does not install dependencies automatically.

    If the ImportExcel module is not available, Excel export will be skipped and
    a warning will be issued. CSV output will still be generated.

    To enable Excel export, install the module if required:
    Install-Module -Name ImportExcel
    #>
    param([CmdletBinding()]
        [Parameter(Mandatory = $true, ValueFromPipeline = $true)]
        [ValidateNotNullOrEmpty()]
        [System.IO.FileInfo[]]$Logfile)
    
    Begin {
        [Console]::CursorVisible = $false
        Clear-Host
        $Logfiles = @()
        $Percent = 0
        Write-Host("`n`n`n`n`n`n`n`n _  __        _           `n| |/ / _   _ | |__   _   _  ___  `n| ' / | | | || '_ \ | | | |/ __| `n| . \ | |_| || |_) || |_| |\__ \ `n|_|\_\ \__,_||_.__/  \__,_||___/ `n           +------+`n          /      /|`n         +------+ |`n         |      | |`n         |      | +`n         |      |/`n         +------+`n  We make the complex simple`n`n") -ForegroundColor Red
    }

    Process {
        $Logfiles += $Logfile
    }
    
    end {
        $PercentInc = (100 / $Logfiles.Count)
        Write-Progress -Activity "Processing Logs... $([math]::round($Percent,2))% Complete" -PercentComplete $Percent
        Foreach ($Logfile in $Logfiles) {
            #Check for output folder, if not found create it.
            if (!(Test-Path C:\Temp\Cisco)) { New-Item C:\Temp\Cisco -ItemType Directory | Out-Null }

            #Set up error action for Try/Catch, Store logfile location in memory and import data.
            $ErrorActionPreference = 'STOP'
            $LogFileInfo = Get-ChildItem $Logfile
            $LogFile = Get-Content $LogFileInfo.FullName

            #Find most occorances of hostname and assume this is the correct name
            try {
                $Hostname = ($Logfile | Where-Object { $_ -match 'hostname' } | Group-Object | Sort-Object Count -Descending | Select-Object -First 1).name.split(" ")[1] 
            }
            catch {
                $Hostname = 'Hostname not found'
            }
                
            #Find serial number
            try {
                $Matches.Clear()
                $InventoryIndex = $Logfile.IndexOf(($Logfile | Where-Object { $_ -Match "show inv" }))
                $Description = $Logfile[$InventoryIndex + 1].split('"')[3]
                $Logfile[$InventoryIndex + 2] -match '(?<=SN:\s)\S+' | out-null
                $SerialNumber = $Matches[0]
                $SerialArray = @()
                if ($SerialNumber -match 'hostname' -or !$SerialNumber -or $SerialNumber -match 'show inv') {
                    ($logfile | Where-Object { $_ -match 'System Serial Number' } | Select-Object -First 1) -match ':\s(.+)' | Out-Null
                    $SerialNumber = $matches[1]
                    ($logfile | Where-Object { $_ -match 'Model Number' } | Select-Object -First 1) -match ':\s(.+)' | Out-Null
                    $Description = $Matches[1]
                }
                $SerialArray = [PSCustomObject]@{
                    LogFile      = $LogFileInfo.BaseName
                    Description  = $Description
                    SerialNumber = $SerialNumber
                }
            }
            catch {
                $SerialArray = 'Serial number information not found'
            }

            #Find system version and pull just the version
            try {
                $Version = ($Logfile | Where-Object { $_ -match 'System Version' }).Split(":")[1].trim()
            }
            catch {
                try {
                    if (($Logfile | Where-Object { $_ -match 'sh ver' })) {
                        $Index = $Logfile | Where-Object { $_ -match 'sh ver' } | ForEach-Object { $Logfile.IndexOf($_) }
                        $logfile[$Index + 1] -match 'Version\s+([^,]+)' | Out-Null
                        $Version = $Matches[1]
                    }
                    elseif (($Logfile | Where-Object { $_ -match 'show ver' })) {
                        $Index = $Logfile | Where-Object { $_ -match 'show ver' } | ForEach-Object { $Logfile.IndexOf($_) }
                        $logfile[$Index + 1] -match 'Version\s+([^,]+)' | Out-Null
                        $Version = $Matches[1]
                    }
                    if (!$Version) { ($Logfile | Where-Object { $_ -match 'Cisco IOS Software,' -or $_ -match 'Cisco IOS XE Software,' } | Select-Object -First 1) `
                    -match 'Version\s+([^,]+)' | Out-Null; $Version = $Matches[1] }
                }
                catch {
                    $Version = 'Version not found'
                }
            }

            #Locate Base Eithernet MAC Address and pull with Regex
            try {
                $MACs = $Logfile | Where-Object { $_ -match 'base ethernet' }
                $BaseMACaddresses = ([regex]::Matches($MACs, '([0-9A-Fa-f]{2}([-:])){5}[0-9A-Fa-f]{2}|([0-9A-Fa-f]{4}\.){2}[0-9A-Fa-f]{4}') | Select-Object -First 1).Value
            }
            catch {
                $BaseMACaddresses = 'Base MAC address not found'
            }
            $HostInformation = [PSCustomObject]@{
                LogFile        = $LogFileInfo.BaseName
                Hostname       = $Hostname
                Version        = $Version
                Serial         = $SerialArray.SerialNumber
                Description    = $SerialArray.Description
                BaseMACaddress = $BaseMACaddresses
            }

            #Identify number of switches in config file
            try {
                $SwitchPortsModel = $Logfile | Where-Object { $_ -match 'Switch Ports Model' }
                if ($SwitchPortsModel) {
                    $TableLocation = $Logfile.IndexOf(($Logfile | Where-Object { $_ -match '^Switch\s+Ports\s+Model\s+SW Version\s+SW Image' } | Select-Object -First 1))
                    $SwitchArray = @()
                    $Table = @()
                    if ($TableLocation -ge 0) {
                        for ($i = $TableLocation; $i -lt $logfile.Count; $i++) {
                            if ($logfile[$i] -match '^\s*$') { break }  # stop at blank line
                            $table += $logfile[$i]
                        }
                    }
                    Foreach ($Record in $($table | Where-Object { $_ -notmatch 'Switch Ports Model' -and $_ -notmatch '------' })) {
                        $Record -match '^\s*\*?\s*(\d+)\s+(\d+)\s+(\S+)\s+(\S+)\s+(\S+)' | out-null
                        $SwitchArray += [PSCustomObject]@{
                            LogFile         = $LogFileInfo.BaseName
                            Switch          = $Matches[1]
                            Ports           = $Matches[2]
                            Model           = $Matches[3]
                            SoftwareVersion = $Matches[4]
                            SoftwareImage   = $Matches[5]
                        }
                    }
                }
                else {
                    $SwitchArray = 'No Switch/Ports/Model data found'
                }
            }
            catch {
                $SwitchArray = 'No Switch/Ports/Model data found'
            }

            #Collate Spanning Tree Bridge Priority
            $STPBridgePriority = $logfile | Where-Object { $_ -match 'Bridge ID  Priority' }
            $STPArray = @()
            try {
                Foreach ($STPBridge in $STPBridgePriority) {
                    $Array = ($STPBridge -replace '^\s*(Bridge ID)\s+(Priority)\s+(\d+)\s+\((priority)\s+(\d+)\s+(sys-id-ext\s+\d+)\)', '$1 $2,$3,$4,$5 $6').Split(',')
                    $STPArray += [PSCustomObject]@{
                        LogFile        = $LogFileInfo.BaseName
                        BridgePriority = $Array[1]
                        BasePriority   = $Array[3]
                    }
                }
            }
            catch {
                $STPArray = 'No Spanning-Tree Bridge information found'
            }

            #Gather Spanning-Tree VLAN information
            try {
                $SpanningTreeVLAN = @()
                $SpanningTreeVLANrecords = ($Logfile | Where-Object { $_ -match 'spanning-tree v' } | Sort-Object -Unique)

                if ($SpanningTreeVLANrecords) {
                    Foreach ($record in $SpanningTreeVLANrecords) {
                        if ($record -like 'no*') {
                            $record = $record.split(' ')
                            $SpanningTreeVLAN += [PSCustomObject]@{
                                LogFile  = $LogFileInfo.BaseName
                                VLAN     = $record[3]
                                Priority = 'N/A'
                                Enabled  = $False
                            }
                        }
                        else {
                            $record = $record.split(' ')
                            $SpanningTreeVLAN += [PSCustomObject]@{
                                LogFile  = $LogFileInfo.BaseName
                                VLAN     = $record[2]
                                Priority = $record[4]
                                Enabled  = $True
                            }
                        }
                    }
                }
            }
            catch {
                $SpanningTreeVLAN = "No Spanning-Tree VLAN information found."
            }

            #Collate interfaces
            try {
                $InterfaceArray = @()
                $Interfaces = $logfile | Where-Object { $_ -match ', line protocol is' }
                ForEach ($Interface in $Interfaces) {
                    $Index = $Logfile.IndexOf($Interface) + 1
                    if ($Logfile[$Index] -notmatch 'address is') { $Index += 1 }
                    $InterfaceMACaddress = [regex]::Match($($logfile[$Index]), '\b[0-9A-Fa-f]{4}(\.[0-9A-Fa-f]{4}){2}\b').Value
                    $Array = ($Interface -replace '^(.*?)(\d)', '$1,$2').Replace(' is ', ',').replace(' line', 'line').split(',')
                    $InterfaceArray += [PSCustomObject]@{
                        LogFile            = $LogFileInfo.BaseName
                        InterfaceType      = $Array[0]
                        Interface          = $Array[1]
                        InterfaceStatus    = $Array[2]
                        InterfaceAddress   = $InterfaceMACaddress
                        LineProtocolStatus = $Array[4]
                    }
                }
            }
            catch {
                $InterfaceArray = "No interfaces detected"
            }

            #Locate and store CDP Neighbo(u)rs
            try {
                $TableLocation = $Logfile.IndexOf(($Logfile | Where-Object { $_ -match '^Device-ID\s+Local Intrfce\s+Hldtme\s+Capability\s+Platform\s+Port ID' `
                -or $_ -match '^Device ID\s+Local Intrfce\s+Holdtme\s+Capability\s+Platform\s+Port ID' } | Select-Object -First 1))
                $table = @()

                if ($TableLocation -ge 0) {
                    for ($i = $TableLocation; $i -lt $logfile.Count; $i++) {
                        if ($logfile[$i] -match '^(?:\s*$|\s*\S+#\s*)$') { break }  # stop at blank line or if a new console line is found
                        $table += $logfile[$i]
                    }
                }
                
                $regexFive = '^\s*(\S+)\s+(\d+)\s+([A-Z ]+?)\s+(\S+)\s+(\S+)\s*$'
                $regexSix = '^\s*(\S+)\s+(\S+)\s+(\d+)\s+([A-Z ]+?)\s+(\S+)\s+(\S+)\s*$'
                if ($table[0] -match 'Holdtme') {
                    $RegexFive = '^\s*(\S+\s+\S+)\s+(\d+)\s+((?:[A-Z]\s+)+[A-Z])\s+(\S+)\s+(\S+\s+\S+)\s*$'
                    $regexSix = '^(\S+)\s+([A-Za-z]\S*(?:\s+\d+/\d+/\d+)?)\s+(\d+)\s+((?:[A-Z]\s+)+[A-Z]?)\s+(\S+)\s+([A-Za-z]\S*(?:\s+\d+/\d+/\d+)?)\s*$'
                }

                $Exit = 0
                $CDPneighborTable = @()
                $Array = @()
                $Line = 1
                $Matches.Clear()
                Do {
                    if (([regex]::Matches($table[$line], ' ')).Count -eq 0) { $LineType = 1 } 
                    elseif ($table[$line][0] -eq ' ') { $LineType = 5 }
                    else { $LineType = 6 }

                    if ($lineType -eq 1) {
                        $match = $table[$Line + 1] -match $regexFive
                        if (!$match) { $table[$Line + 1] -match '^\s*(\S+(?:\s+\S+)*)\s{2,}(\d+)\s{2,}([A-Z])\s{2,}(\S+)\s+(\S+(?:\s+\S+)*)\s*$' | Out-Null }
                        $CDPneighborTable += [PSCustomObject]@{
                            LogFile    = $LogFileInfo.BaseName
                            DeviceID   = $table[$Line].trim()
                            LocalIntf  = $Matches[1]
                            Holdtime   = $Matches[2]
                            Capability = $Matches[3]
                            Platform   = $Matches[4]
                            PortID     = $Matches[5]
                        }
                        $Line += 2
                    }
                    else {
                        if ($table[$Line] -match $regexSix | Out-Null) {
                            $CDPneighborTable += [PSCustomObject]@{
                                LogFile    = $LogFileInfo.BaseName
                                DeviceID   = $Matches[1]
                                LocalIntf  = $Matches[2]
                                Holdtime   = $Matches[3]
                                Capability = $Matches[4]
                                Platform   = $Matches[5]
                                PortID     = $Matches[6]
                            }
                        }
                        else {
                            $record = $table[$line] -split '\s{2,}'
                            $CDPneighborTable += [PSCustomObject]@{
                                LogFile    = $LogFileInfo.BaseName
                                DeviceID   = $record[0]
                                LocalIntf  = $record[1]
                                Holdtime   = $record[2]
                                Capability = $record[3]
                                Platform   = ($record[4] -split '\s+', 2)[0]
                                PortID     = ($record[4] -split '\s+', 2)[1]
                            }
                        }
                        $Line += 1
                    }
                    if ($table[$Line].length -le 1) { $Exit = 1 }
                }While ($Exit -eq 0)
            }
            catch {
                $CDPneighborTable = "CDP Neighbo(u)rs not detected"
            }

            #Check each output to decide if it is a table or an 'no information' string and output accordingly
            if ($HostInformation.GetType().Name -ne 'String') {
                $HostInformation | Export-csv C:\Temp\Cisco\HostInformation.csv -NoTypeInformation -Append
            }
            else {
                "$($LogFileInfo.BaseName) - $HostInformation" | Out-File c:\temp\Errors.txt -Append
            }

            if ($SwitchArray.GetType().Name -ne 'String') {
                $SwitchArray | Export-csv C:\Temp\Cisco\SwitchInformation.csv -NoTypeInformation -Append
            }
            else {
                "$($LogFileInfo.BaseName) - $SwitchArray" | Out-File c:\temp\Errors.txt -Append
            }

            if ($STPArray.GetType().Name -ne 'String') {
                $STPArray | Export-csv C:\Temp\Cisco\SpanningTreeBridgePriority.csv -NoTypeInformation -Append
            }
            else {
                "$($LogFileInfo.BaseName) - $STPArray" | Out-File c:\temp\Errors.txt -Append
            }

            if ($SpanningTreeVLAN.GetType().Name -ne 'String') {
                $SpanningTreeVLAN | Export-csv C:\Temp\Cisco\SpanningTreeVLANinformation.csv -NoTypeInformation -Append
            }
            else {
                "$($LogFileInfo.BaseName) - $SpanningTreeVLAN" | Out-File c:\temp\Errors.txt -Append
            }

            if ($InterfaceArray.GetType().Name -ne 'String') {
                $InterfaceArray | Export-csv C:\Temp\Cisco\InterfaceInformation.csv -NoTypeInformation -Append
            }
            else {
                "$($LogFileInfo.BaseName) - $InterfaceArray" | Out-File c:\temp\Errors.txt -Append
            }

            if ($CDPneighborTable.GetType().Name -ne 'String') {
                $CDPneighborTable | Export-csv C:\Temp\Cisco\CDPNeighborInformation.csv -NoTypeInformation -Append
            }
            else {
                "$($LogFileInfo.BaseName) - $CDPneighborTable" | Out-File c:\temp\Errors.txt -Append
            }

            $Percent += $PercentInc
            Write-Progress -Activity "Processing Logs... $([math]::round($Percent,2))% Complete"  -PercentComplete $Percent
        }
        Write-Host("╔════════════════════════════════════════════════════════════════════════════════════════════════════════════════════════╗")
        Write-Host("║") -NoNewLIne;Write-Host('Log processing complete ') -ForegroundColor Cyan -NoNewline;Write-Host('√') -ForegroundColor Green -NoNewline;Write-Host("                                                                                               ║")

        #Remove Duplicates (if present)
        $CSVFiles = Get-ChildItem c:\temp\Cisco\*.csv
        $Percent = 0
        $PercentInc = (100 / $CSVFiles.Count)
        Write-Progress -Activity "Removing Redundant Entries... 0% Complete"  -PercentComplete $Percent
        Foreach ($CSVFile in $CSVFiles) {
            $Source = Import-csv $CSVFile | Sort-Object * -Unique 
            $Errors = Get-Content c:\temp\Errors.txt | Sort-Object -Unique
            Start-Sleep 1
            $Source | Sort-Object LogFile | Export-csv $CSVFile -NoTypeInformation
            $Errors | Out-File c:\temp\Errors.txt
            $Percent += $PercentInc
            Write-Progress -Activity "Removing Redundant Entries... $([math]::round($Percent,2))% Complete"  -PercentComplete $Percent
        }
        Write-Host("║") -NoNewLIne;Write-Host('Redundant entry processing complete ') -ForegroundColor Cyan -NoNewline;Write-Host('√') -ForegroundColor Green -NoNewline;Write-Host("                                                                                   ║")
            
        #Below code combines all csv files into an Excel workbook but requires Excel module to be installed on the machine running the report.
        #Combines all of the generated reports into a single spreadsheet
        if(-not (Get-Module -ListAvailable -Name ImportExcel))
        {
            Write-Host("║") -NoNewLIne;Write-Host('Skipping compiling log report, ImportExcel module not installed.') -ForegroundColor Red -NoNewline;Write-Host("                                                        ║")
            Write-Host("║") -NoNewLIne;Write-Host('Compiling log report complete ') -ForegroundColor Cyan -NoNewline;Write-Host('X') -ForegroundColor Red -NoNewline;Write-Host("                                                                                         ║")
            Write-Host("║") -NoNewLIne;Write-Host('Please find list of generated reports.') -NoNewline;Write-Host("                                                                                  ║")
            Write-Host("║") -NoNewLIne;Write-Host('Workbook creation skipped due to the ImportExcel module not being installed, see Help for more details') -ForegroundColor Yellow -NoNewline;Write-Host("                  ║")
            Write-Host("╚════════════════════════════════════════════════════════════════════════════════════════════════════════════════════════╝")
        }
        else {
                try {
                    Set-ExecutionPolicy Unrestricted -Scope CurrentUser
                    Import-Module importexcel | out-null
                    $csvFiles = Get-ChildItem "C:\Temp\Cisco\*.csv"
                    $outputFile = "C:\Temp\Cisco\Combined.xlsx"
                    $Percent = 0
                    $PercentInc = (100 / $CSVFiles.Count)
                    Write-Progress -Activity "Compiling Log Report... 0% Complete"  -PercentComplete $Percent
                    if (Test-Path $outputfile) { Remove-Item $outputFile -Force }
                    foreach ($file in $csvFiles) {
                        $sheetName = $file.BaseName  # tab name = file name
                        Import-Csv $file.FullName |
                        Export-Excel -Path $outputFile -WorksheetName $sheetName -AutoSize -Append
                        $Percent += $PercentInc
                        Write-Progress -Activity "Compiling Log Report... $([math]::round($Percent,2))% Complete"  -PercentComplete $Percent
                    }
                    #Report process complete
                    Write-Host("║") -NoNewLIne;Write-Host('Compiling log report complete ') -ForegroundColor Cyan -NoNewline;Write-Host('√') -ForegroundColor Green -NoNewline;Write-Host("                                                                                         ║")
                    Write-Host("║") -NoNewLIne;Write-Host('Please find list of generated reports as well as the spreadsheet called "Combined" which contains all reports, 1 per tab') -ForegroundColor Green -NoNewline;Write-Host("║")
                    Write-Host("╚════════════════════════════════════════════════════════════════════════════════════════════════════════════════════════╝")
        }
        catch {
            
            Write-Host('Please find list of generated reports.  Workbook creation likely failed due to the ImportExcel module not being installed, see Help for more details') -ForegroundColor Yellow
        }
        }
        Start-Process 'C:\Temp\Cisco'
        [Console]::CursorVisible = $true
    }
}