<#
    Made by Arthur Chambost
    Interactive AD Extract (Users or Computers) -> one CSV (Excel friendly, delimiter ';').

    Script Flow:
    0) Ensure that Attributes default files exists
    1) Choose Users or Computers (2 buttons)
    2) Popup: select single or multiple OU  + Enabled/Disabled dropdown menu
    3) Popup: choose attributes (friendly names), loaded from CSV config files
        - Config files include meta-columns (ObjectType, SourceOU, ExportDate)
    4) Save dialog
    5) Export the CSV
#>

# Replace your domain here
# Example: "DC=contoso,DC=com"
$DomainDN = "DC=contoso,DC=com"

# Config folder for attributes definition
$IncludeFolder = Join-Path -Path $PSScriptRoot -ChildPath "Include"

# Attributes config filenames
$UserAttributesFile     = Join-Path $IncludeFolder "Attributes_User.csv"
$ComputerAttributesFile = Join-Path $IncludeFolder "Attributes_Computer.csv"

# Check if AD module is installed
try {
    Import-Module ActiveDirectory -ErrorAction Stop
} catch {
    Write-Error "ActiveDirectory module not found. Please install RSAT (AD module) and re-run."
    return
}

# WinForms for popups
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

function Test-ConfigFilesExist {
    <#
      Ensure that Attributes default files exists
      Please use the files and path from Github or change variables above
    #>
    param(
        [string]$IncludeFolder,
        [string]$UserAttributesFile,
        [string]$ComputerAttributesFile
    )

    if (-not (Test-Path $IncludeFolder)) {Write-Host("no-folder"); return $null }

    if (-not (Test-Path $UserAttributesFile)) {Write-Host("no-user"); return $null }

    if (-not (Test-Path $ComputerAttributesFile)) {Write-Host("no-comp"); return $null }

    return (1)
}

function Import-Attributes {
    <#
      Loads attributes from CSV config file.
      Returns an array of objects with FriendlyName (CSV Header), Key, Type (AD/Meta)
    #>
    param(
        [Parameter(Mandatory)] [string]$Path
    )

    if (-not (Test-Path $Path)) {
        throw "Attributes config file not found: $Path"
    }

    $fields = Import-Csv -Path $Path

    # Basic validation
    foreach ($f in $fields) {
        if (-not $f.FriendlyName -or -not $f.Key -or -not $f.Type) {
            throw "Invalid attributes config row. Each row must have FriendlyName, Key, Type. File: $Path"
        }
        if ($f.Type -notin @("AD","Meta")) {
            throw "Invalid Type '$($f.Type)' in attributes config. Only AD or Meta allowed. File: $Path"
        }
    }

    return $fields
}

function Get-UserOrComputer {
    <#
      Two-button popup
      Returns "User" or "Computer"
    #>
    $form = New-Object System.Windows.Forms.Form
    $form.Text = "AD Extract - Choose object type"
    $form.Size = New-Object System.Drawing.Size(380, 160)
    $form.StartPosition = "CenterScreen"
    $form.Topmost = $true

    $label = New-Object System.Windows.Forms.Label
    $label.Text = "What do you want to export?"
    $label.AutoSize = $true
    $label.Location = New-Object System.Drawing.Point(15, 15)
    $form.Controls.Add($label)

    $btnUsers = New-Object System.Windows.Forms.Button
    $btnUsers.Text = "Users"
    $btnUsers.Size = New-Object System.Drawing.Size(150, 45)
    $btnUsers.Location = New-Object System.Drawing.Point(20, 55)
    $form.Controls.Add($btnUsers)

    $btnComputers = New-Object System.Windows.Forms.Button
    $btnComputers.Text = "Computers"
    $btnComputers.Size = New-Object System.Drawing.Size(150, 45)
    $btnComputers.Location = New-Object System.Drawing.Point(195, 55)
    $form.Controls.Add($btnComputers)

    $script:choice = $null

    $btnUsers.Add_Click({ $script:choice = "User"; $form.Close() })
    $btnComputers.Add_Click({ $script:choice = "Computer"; $form.Close() })

    [void]$form.ShowDialog()
    
    return $script:choice
}

function Get-ChildOUs {
    <#
      Returns direct child OUs for a given DN (one level).
      Used to populate the OU tree dynamically.
    #>
    param(
        [Parameter(Mandatory)] [string]$BaseDN
    )

    $params = @{
        Filter      = "*"
        SearchBase  = $BaseDN
        SearchScope = "OneLevel"
        Properties  = @("DistinguishedName","Name")
    }

    Get-ADOrganizationalUnit @params | Sort-Object Name
}

function Get-OUSelectionPopup {
    <#
      Organizational Unit TreeView with:
        - Multi-select via checkboxes
        - Dropdown filter: All / Enabled only / Disabled only
        - If parent OU selected, redundant child OUs are automatically removed

    Add a root node = DomainDN
    Use lazy loading: when a node expands, query AD for child OUs and add them
    Use checkbox cascade: checking a node checks all its children

    Returns:
        [PSCustomObject]@{
          SelectedOUs = <string[]>
          EnabledMode = "All"|"EnabledOnly"|"DisabledOnly"
        }
      or $null if cancelled.
    #>
    param(
        [Parameter(Mandatory)] [string]$DomainDN
    )

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Select OU(s) + Filter"
    $form.Size = New-Object System.Drawing.Size(740, 540)
    $form.StartPosition = "CenterScreen"
    $form.Topmost = $true

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = "Select one or multiple OUs (sub-OUs included). Choose Enabled filter:"
    $lbl.AutoSize = $true
    $lbl.Location = New-Object System.Drawing.Point(10, 12)
    $form.Controls.Add($lbl)

    $cmb = New-Object System.Windows.Forms.ComboBox
    $cmb.DropDownStyle = "DropDownList"
    $cmb.Items.AddRange(@("All","Enabled only","Disabled only"))
    $cmb.SelectedIndex = 0
    $cmb.Location = New-Object System.Drawing.Point(10, 35)
    $cmb.Size = New-Object System.Drawing.Size(200, 25)
    $form.Controls.Add($cmb)

    $tree = New-Object System.Windows.Forms.TreeView
    $tree.CheckBoxes = $true
    $tree.Location = New-Object System.Drawing.Point(10, 70)
    $tree.Size = New-Object System.Drawing.Size(705, 390)
    $tree.HideSelection = $false
    $form.Controls.Add($tree)

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = "OK"
    $btnOk.Location = New-Object System.Drawing.Point(560, 470)
    $btnOk.Size = New-Object System.Drawing.Size(75, 32)
    $form.Controls.Add($btnOk)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = "Cancel"
    $btnCancel.Location = New-Object System.Drawing.Point(640, 470)
    $btnCancel.Size = New-Object System.Drawing.Size(75, 32)
    $form.Controls.Add($btnCancel)

    # Root node is just a container label (Domain DN). Children are OUs only.
    $root = New-Object System.Windows.Forms.TreeNode
    $root.Text = $DomainDN
    $root.Tag  = $DomainDN
    [void]$tree.Nodes.Add($root)

    # Dummy child to show expand arrow
    [void]$root.Nodes.Add("Loading...")

    # Dynamic load of children on expand
    $tree.add_BeforeExpand({
        param($src, $evt)
        $node = $evt.Node

        if ($node.Nodes.Count -eq 1 -and $node.Nodes[0].Text -eq "Loading...") {
            $node.Nodes.Clear()
            try {
                $children = Get-ChildOUs -BaseDN $node.Tag
                foreach ($ou in $children) {
                    $n = New-Object System.Windows.Forms.TreeNode
                    $n.Text = $ou.Name
                    $n.Tag  = $ou.DistinguishedName

                    # Add dummy for expand arrow; replaced on expand if it has children
                    [void]$n.Nodes.Add("Loading...")
                    [void]$node.Nodes.Add($n)
                }
            } catch {
                [void]$node.Nodes.Add("(Error loading OUs)")
            }
        }
    })

    # Checkbox cascade to children (quality-of-life)
    $tree.add_AfterCheck({
        param($src, $evt)

        # Prevent recursion loop
        if ($form.Tag -eq "busy") { return }
        $form.Tag = "busy"
        try {
            foreach ($child in $evt.Node.Nodes) {
                if ($child -is [System.Windows.Forms.TreeNode]) {
                    $child.Checked = $evt.Node.Checked
                }
            }
        } finally {
            $form.Tag = $null
        }
    })

    $script:result = $null

    $btnOk.Add_Click({
        # Collect checked nodes which represent OUs
        $checked = New-Object System.Collections.Generic.List[string]

        function Select-Checked([System.Windows.Forms.TreeNode]$node) {
            # Root is not an OU; only add if it's a real OU DN.
            # We still keep it safe: only accept nodes that look like an OU DN.
            if ($node.Checked -and $node.Tag -and ($node.Tag -like "OU=*")) {
                $checked.Add([string]$node.Tag)
            }
            foreach ($c in $node.Nodes) {
                if ($c -is [System.Windows.Forms.TreeNode]) { Select-Checked $c }
            }
        }

        foreach ($n in $tree.Nodes) { Select-Checked $n }

        if ($checked.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show(
                "Please select at least one OU.",
                "No OU selected",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
            return
        }

        $enabledMode = switch ($cmb.SelectedItem.ToString()) {
            "All"          { "All" }
            "Enabled only" { "EnabledOnly" }
            "Disabled only"{ "DisabledOnly" }
            default        { "All" }
        }

        $script:result = [pscustomobject]@{
            SelectedOUs = ($checked | Select-Object -Unique)
            EnabledMode = $enabledMode
        }

        $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $form.Close()
    })

    $btnCancel.Add_Click({
        $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
        $form.Close()
    })

    $dialog = $form.ShowDialog()
    if ($dialog -ne [System.Windows.Forms.DialogResult]::OK) { return $null }

    Write-Host($script:result)
    return $script:result
}

function Get-Attributes {
    <#
      Attributes selection based on CSV (friendly names)
      Returns the selected field rows (FriendlyName, Key, Type)
    #>
    param(
        [Parameter(Mandatory)] [array]$attributesFields,
        [Parameter(Mandatory)] [string]$Title
    )

    $form = New-Object System.Windows.Forms.Form
    $form.Text = $Title
    $form.Size = New-Object System.Drawing.Size(720, 560)
    $form.StartPosition = "CenterScreen"
    $form.Topmost = $true

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = "Select attributes to export (friendly column names)."
    $lbl.AutoSize = $true
    $lbl.Location = New-Object System.Drawing.Point(10, 10)
    $form.Controls.Add($lbl)

    $txtSearch = New-Object System.Windows.Forms.TextBox
    $txtSearch.Location = New-Object System.Drawing.Point(10, 35)
    $txtSearch.Size = New-Object System.Drawing.Size(680, 25)
    #$txtSearch.PlaceholderText = "Type to filter attributes..." (TO DISABLE IF CLASSIC .NET USED)
    $form.Controls.Add($txtSearch)

    $list = New-Object System.Windows.Forms.CheckedListBox
    $list.Location = New-Object System.Drawing.Point(10, 65)
    $list.Size = New-Object System.Drawing.Size(680, 400)
    $list.CheckOnClick = $true
    $form.Controls.Add($list)

    $btnAll = New-Object System.Windows.Forms.Button
    $btnAll.Text = "Select All"
    $btnAll.Location = New-Object System.Drawing.Point(10, 475)
    $btnAll.Size = New-Object System.Drawing.Size(95, 32)
    $form.Controls.Add($btnAll)

    $btnNone = New-Object System.Windows.Forms.Button
    $btnNone.Text = "Select None"
    $btnNone.Location = New-Object System.Drawing.Point(110, 475)
    $btnNone.Size = New-Object System.Drawing.Size(95, 32)
    $form.Controls.Add($btnNone)

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = "OK"
    $btnOk.Location = New-Object System.Drawing.Point(535, 475)
    $btnOk.Size = New-Object System.Drawing.Size(75, 32)
    $form.Controls.Add($btnOk)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = "Cancel"
    $btnCancel.Location = New-Object System.Drawing.Point(615, 475)
    $btnCancel.Size = New-Object System.Drawing.Size(75, 32)
    $form.Controls.Add($btnCancel)

    # Keep original mapping: display string -> attribute object
    $map = @{}
    $all = $attributesFields

    function Update-AttributeList([string]$filter) {
        $list.Items.Clear()
        $map.Clear()

        $filtered = if ([string]::IsNullOrWhiteSpace($filter)) {
            $all
        } else {
            $f = $filter.ToLowerInvariant()
            $all | Where-Object { $_.FriendlyName.ToLowerInvariant().Contains($f) -or $_.Key.ToLowerInvariant().Contains($f) -or $_.Type.ToLowerInvariant().Contains($f) }
        }

        foreach ($field in $filtered) {
            # Show both friendly + key to help maintenance
            $display = "{0}   [{1}:{2}]" -f $field.FriendlyName, $field.Type, $field.Key
            [void]$list.Items.Add($display, $false)
            $map[$display] = $field
        }
    }

    Update-AttributeList ""

    $txtSearch.Add_TextChanged({ Update-AttributeList $txtSearch.Text })

    $btnAll.Add_Click({ for ($i=0; $i -lt $list.Items.Count; $i++) { $list.SetItemChecked($i, $true) } })
    $btnNone.Add_Click({ for ($i=0; $i -lt $list.Items.Count; $i++) { $list.SetItemChecked($i, $false) } })

    $script:selected = $null

    $btnOk.Add_Click({
        $picked = New-Object System.Collections.Generic.List[object]
        foreach ($item in $list.CheckedItems) {
            $picked.Add($map[[string]$item])
        }

        if ($picked.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show(
                "Please select at least one attribute.",
                "No attributes selected",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
            return
        }

        $script:selected = $picked.ToArray()
        $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $form.Close()
    })

    $btnCancel.Add_Click({
        $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
        $form.Close()
    })

    $dialog = $form.ShowDialog()
    if ($dialog -ne [System.Windows.Forms.DialogResult]::OK) { return $null }

    return $script:selected
}

function Show-SaveFileDialog {
    <#
      Save dialog for the output CSV.
      Returns full path or $null if cancelled.
    #>
    param(
        [Parameter(Mandatory)] [string]$SuggestedName
    )

    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    $dlg.Filter = "CSV files (*.csv)|*.csv|All files (*.*)|*.*"
    $dlg.FileName = $SuggestedName
    $dlg.OverwritePrompt = $true
    $dlg.Title = "Save AD Extract as CSV"

    if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
        return $null
    }

    return $dlg.FileName
}

function Remove-RedundantOUs {
    <#
    Removes redundant child OUs when a parent OU is selected

    Example:
    Selected: OU=Child,OU=Parent,DC=x,DC=y  AND OU=Parent,DC=x,DC=y

    -> keep only OU=Parent
    #>
    param(
        [Parameter(Mandatory)] [string[]]$SelectedOUs
    )

    # Normalize & unique
    $unique = $SelectedOUs | Where-Object { $_ } | Select-Object -Unique

    # Sort by DN length ASC so we keep parents first
    $sorted = $unique | Sort-Object Length

    $kept = New-Object System.Collections.Generic.List[string]

    foreach ($ou in $sorted) {
        $isRedundant = $false
        foreach ($k in $kept) {
            # ou is child of k if it ends with ",<parentDN>"
            if ($ou -eq $k -or $ou.ToLowerInvariant().EndsWith("," + $k.ToLowerInvariant())) {
                $isRedundant = $true
                break
            }
        }
        if (-not $isRedundant) { $kept.Add($ou) }
    }

    return $kept.ToArray()
}

function Convert-ToFlatValue {
    <#
      Ensures values are CSV-friendly (Excel-friendly).
      - Arrays are joined with ' | '
      - DateTime becomes ISO-like string
    #>
    param([object]$Value)

    if ($null -eq $Value) { return $null }

    if ($Value -is [DateTime]) {
        return $Value.ToString("yyyy-MM-dd HH:mm:ss")
    }

    if ($Value -is [System.Array]) {
        return ($Value | ForEach-Object { $_.ToString() }) -join " | "
    }

    return $Value.ToString()
}

function Get-ADObjectsFromOUs {
    <#
      Reads AD objects (Users or Computers) from selected OUs
      Applies enabled filter mode: All / EnabledOnly / DisabledOnly

      Returns: array of AD objects
    #>
    param(
        [Parameter(Mandatory)] [ValidateSet("User","Computer")] [string]$ObjectType,
        [Parameter(Mandatory)] [string[]]$OUs,
        [Parameter(Mandatory)] [ValidateSet("All","EnabledOnly","DisabledOnly")] [string]$EnabledMode,
        [Parameter(Mandatory)] [string[]]$Properties
    )

    $allResults = New-Object System.Collections.Generic.List[object]

    # Build the PowerShell AD filter based on enabled mode
    $filterScript = switch ($EnabledMode) {
    "EnabledOnly"  { "Enabled -eq `$true" }
    "DisabledOnly" { "Enabled -eq `$false" }
    default        { "*" }
}


    $idx = 0
    foreach ($ou in $OUs) {
        $idx++
        Write-Progress -Activity "AD Extract" -Status "Querying OU $idx / $($OUs.Count)" -PercentComplete (($idx / $OUs.Count) * 100)

        try {
            $params = @{
                Filter     = $filterScript
                SearchBase = $ou
                SearchScope= "Subtree"
                Properties = $Properties
            }

            $items = if ($ObjectType -eq "User") {
                Get-ADUser @params
            } else {
                Get-ADComputer @params
            }

            foreach ($i in $items) { $allResults.Add($i) }
        }
        catch {
            Write-Warning "Failed querying OU: $ou :: $($_.Exception.Message)"
        }
    }

    Write-Progress -Activity "AD Extract" -Completed
    return $allResults.ToArray()
}

function Format-ExportRows {
    <#
    Converts AD objects into PSCustomObjects with FRIENDLY column headers
    as defined by selected attributes. Also adds meta columns.

    Meta keys supported:
        - ObjectType
        - SourceOU
        - ExportDate

    Note: We add SourceOU per row based on which OU matched the object DN.
    This is approximate: we find the first selected OU that is a suffix of the DN.
    #>
    param(
        [Parameter(Mandatory)] [ValidateSet("User","Computer")] [string]$ObjectType,
        [Parameter(Mandatory)] [object[]]$AdObjects,
        [Parameter(Mandatory)] [string[]]$SelectedOUs,
        [Parameter(Mandatory)] [object[]]$SelectedAttributes
    )

    $exportDate = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")

    # Helper: determine which selected OU is the "source" for this object
    function Get-SourceOUForDN([string]$dn, [string[]]$ouList) {
        foreach ($ou in ($ouList | Sort-Object Length -Descending)) {
            if ($dn.ToLowerInvariant().EndsWith("," + $ou.ToLowerInvariant()) -or $dn.ToLowerInvariant().EndsWith($ou.ToLowerInvariant())) {
                return $ou
            }
        }
        return $null
    }

    $rows = New-Object System.Collections.Generic.List[object]

    foreach ($obj in $AdObjects) {

        $dn = $obj.DistinguishedName
        $sourceOU = if ($dn) { Get-SourceOUForDN -dn $dn -ouList $SelectedOUs } else { $null }

        $row = [ordered]@{}

        foreach ($field in $SelectedAttributes) {
            $colName = $field.FriendlyName
            $key     = $field.Key
            $type    = $field.Type

            if ($type -eq "Meta") {
                switch ($key) {
                    "ObjectType" { $row[$colName] = $ObjectType }
                    "SourceOU"   { $row[$colName] = $sourceOU }
                    "ExportDate" { $row[$colName] = $exportDate }
                    default      { $row[$colName] = $null } # Unknown meta key
                }
            }
            else {
                # AD attribute
                $row[$colName] = Convert-ToFlatValue $obj.$key
            }
        }

        $rows.Add([pscustomobject]$row)
    }

    return $rows.ToArray()
}

try {
    # 0) Ensure that Attributes default files exists
    $defaultFiles = Test-ConfigFilesExist -IncludeFolder $IncludeFolder -UserAttributesFile $UserAttributesFile -ComputerAttributesFile $ComputerAttributesFile
    if (-not $defaultFiles) { Write-Warning "Default Attributes Files do not exist or are not correctly named/located."; return }

    # 1) Choose Users or Computers
    $objectType = Get-UserOrComputer
    if (-not $objectType) { Write-Warning "Cancelled."; return }

    # 2) Choose OU + Enabled filter
    $ouSelection = Get-OUSelectionPopup -DomainDN $DomainDN
    if (-not $ouSelection) { Write-Warning "Cancelled."; return }

    # 2b) Remove redundant child OUs if parent OU is selected
    $selectedOUs = Remove-RedundantOUs -SelectedOUs $ouSelection.SelectedOUs

    # 3) Load attributes from CSV file
    $attributesFile = if ($objectType -eq "User") { $UserAttributesFile } else { $ComputerAttributesFile }
    $attributes = Import-Attributes -Path $attributesFile

    # 4) Choose Attributes from list for selection
    $selectedAttributes = Get-Attributes -attributesFields $attributes -Title "Select attributes to export ($objectType)"
    if (-not $selectedAttributes) { Write-Warning "Cancelled."; return }

    # 5) Decide which AD attributes to request (only AD type)
    $adProperties = ($selectedAttributes | Where-Object Type -eq "AD" | Select-Object -ExpandProperty Key -Unique)

    # 6) Query AD from selected OUs (Subtree) with Enabled filter
    $adObjects = Get-ADObjectsFromOUs -ObjectType $objectType -OUs $selectedOUs -EnabledMode $ouSelection.EnabledMode -Properties $adProperties

    # 7) Build export rows with FRIENDLY headers + meta columns
    $rows = Format-ExportRows -ObjectType $objectType -AdObjects $adObjects -SelectedOUs $selectedOUs -SelectedAttributes $selectedAttributes

    # 8) Save dialog (single CSV always)
    $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
    $suggested = "AD_${objectType}_Extract_${timestamp}.csv"
    $outFile = Show-SaveFileDialog -SuggestedName $suggested
    if (-not $outFile) { Write-Warning "Cancelled."; return }

    # 9) Export CSV for Excel with delimiter ';'
    # Encoding UTF8 is usually best for Excel (especially for accents).
    $rows | Export-Csv -Path $outFile -NoTypeInformation -Encoding UTF8 -Delimiter ';'

    [System.Windows.Forms.MessageBox]::Show(
        "Export completed successfully.`n`nFile: $outFile`nObjects: $($rows.Count)`nEnabled Filter: $($ouSelection.EnabledMode)",
        "AD Extract - Done",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    ) | Out-Null

    Write-Host "Done. CSV saved to: $outFile" -ForegroundColor Green
}
catch {
    [System.Windows.Forms.MessageBox]::Show(
        "An error occurred:`n$($_.Exception.Message)",
        "AD Extract - Error",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    ) | Out-Null
    throw
}