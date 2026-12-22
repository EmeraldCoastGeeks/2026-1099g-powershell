#Requires -Version 7.4
[CmdletBinding()]
param([Parameter(Position = 0)][string] $Directory)

$ErrorActionPreference = 'Stop'
$headers = 'Customer_ID', 'Amount', 'SSN', 'Name', 'Address', 'CityStateZip'

# IRS Form 1099-G Copy B, revision December 2026.
# Rectangles are left, bottom, right, top in PDF points.
$fieldBoxes = [ordered]@{
    'f2_1[0]'  = @(417.6, 687, 446.4, 696.1) # Calendar year
    'f2_11[0]' = @(172.8, 648, 295.2, 662.1) # Recipient TIN
    'f2_12[0]' = @(52.4, 624, 294.5, 638.1) # Recipient name
    'f2_13[0]' = @(52.4, 600, 229.7, 614.1) # Recipient street
    'f2_14[0]' = @(231.4, 600, 294.2, 614.1) # Recipient apartment
    'f2_15[0]' = @(52.4, 576, 136.1, 590.1) # Recipient city/town
    'f2_16[0]' = @(137.8, 576, 193.7, 590.1) # Recipient state/province
    'f2_18[0]' = @(230.4, 576, 295.2, 590.1) # Recipient postal code
    'f2_19[0]' = @(50.4, 552, 295.2, 566.1) # Account number
    'f2_28[0]' = @(403.2, 588, 495.8, 600.1) # Box 10 family leave benefits
}

function Select-InputDirectory {
    $prompt = 'Enter the folder containing your 2026 Form 1099-G PDFs'
    if (!$IsWindows -or [Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
        return Read-Host $prompt
    }

    try {
        Add-Type -AssemblyName System.Windows.Forms
        $picker = [Windows.Forms.FolderBrowserDialog]::new()
    }
    catch {
        return Read-Host $prompt
    }

    try {
        $picker.Description = 'Select the folder containing your 2026 Form 1099-G PDFs'
        $picker.UseDescriptionForTitle = $true
        $picker.ShowNewFolderButton = $false
        if ($picker.ShowDialog() -eq [Windows.Forms.DialogResult]::OK) {
            return $picker.SelectedPath
        }
    }
    finally {
        $picker.Dispose()
    }
}

function Get-CopyBFields($Fields, [bool] $InCopyB = $false) {
    foreach ($field in $Fields) {
        $fieldName = $field.Information.PartialName
        if ($field -is [UglyToad.PdfPig.AcroForms.Fields.AcroNonTerminalField]) {
            Get-CopyBFields $field.Children ($InCopyB -or $fieldName -ceq 'CopyB[0]')
        }
        elseif ($InCopyB -and $field -is [UglyToad.PdfPig.AcroForms.Fields.AcroTextField] -and
            $null -ne $fieldName -and $fieldBoxes.Contains($fieldName)) {
            $field
        }
    }
}

function Get-PdfReferences($Pdf, $Dictionary, [string] $Key) {
    $token = $null
    if (!$Dictionary.Data.TryGetValue($Key, [ref] $token)) {
        return
    }
    if ($token -is [UglyToad.PdfPig.Tokens.IndirectReferenceToken]) {
        $token = $Pdf.Structure.GetObject($token.Data).Data
    }
    if ($token -is [UglyToad.PdfPig.Tokens.ArrayToken]) {
        foreach ($item in $token.Data) {
            if ($item -is [UglyToad.PdfPig.Tokens.IndirectReferenceToken]) {
                $item.Data
            }
        }
    }
}

function Get-FieldsByPage($Pdf) {
    $byPage = @{}
    $form = $null
    if (!$Pdf.TryGetForm([ref] $form)) {
        return $byPage
    }

    $fields = @(Get-CopyBFields $form.Fields)
    $widgetPages = @{}
    if ($fields.Where({ $null -eq $_.PageNumber }, 'First').Count -gt 0) {
        foreach ($page in $Pdf.GetPages()) {
            foreach ($reference in Get-PdfReferences $Pdf $page.Dictionary 'Annots') {
                $widgetPages[$reference] = @($widgetPages[$reference]) + @($page.Number)
            }
        }
    }

    foreach ($field in $fields) {
        $pageNumber = $field.PageNumber
        if ($null -eq $pageNumber) {
            # PDF producers may store the page's widget under the field's /Kids entry.
            $locations = foreach ($reference in Get-PdfReferences $Pdf $field.Dictionary 'Kids') {
                $widgetPages[$reference]
            }
            $candidatePages = @($locations | Where-Object { $null -ne $_ } | Sort-Object -Unique)
            if ($candidatePages.Count -ne 1) {
                if (![string]::IsNullOrWhiteSpace($field.Value)) {
                    throw "Cannot locate a unique page for field $($field.Information.PartialName)."
                }
                continue
            }
            $pageNumber = $candidatePages[0]
        }

        if (!$byPage.ContainsKey($pageNumber)) {
            $byPage[$pageNumber] = @{}
        }
        $fieldName = $field.Information.PartialName
        if ($byPage[$pageNumber].ContainsKey($fieldName)) {
            throw "Page $pageNumber has more than one field named $fieldName."
        }
        $byPage[$pageNumber][$fieldName] = ([string] $field.Value).Trim()
    }
    return $byPage
}

function Read-Box($Words, [double[]] $Box) {
    $left, $bottom, $right, $top = $Box
    $selected = foreach ($word in $Words) {
        $bounds = $word.BoundingBox
        $x = ($bounds.Left + $bounds.Right) / 2
        $y = ($bounds.Bottom + $bounds.Top) / 2
        if ($x -ge $left -and $x -le $right -and $y -ge $bottom -and $y -le $top) {
            $word
        }
    }
    $sortOrder = @(
        @{ Expression = { [Math]::Round($_.Letters[0].StartBaseLine.Y) }; Descending = $true }
        @{ Expression = { $_.BoundingBox.Left } }
    )
    $ordered = $selected | Sort-Object -Property $sortOrder
    return ($ordered.Text -join ' ')
}

function Join-Populated([string[]] $Parts, [string] $Separator) {
    return (($Parts | Where-Object { ![string]::IsNullOrWhiteSpace($_) }) -join $Separator)
}

function Get-1099GRows([string] $PdfPath) {
    $fileName = [IO.Path]::GetFileName($PdfPath)
    $pdf = [UglyToad.PdfPig.PdfDocument]::Open($PdfPath, $null)
    try {
        $fieldsByPage = Get-FieldsByPage $pdf
        foreach ($page in $pdf.GetPages()) {
            $values = $fieldsByPage[$page.Number]
            if ($null -eq $values -or @($values.Values | Where-Object { $_ }).Count -eq 0) {
                $words = @($page.GetWords())
                $matchesTemplate = [Math]::Abs($page.Width - 612) -lt 1 -and
                    [Math]::Abs($page.Height - 792) -lt 1 -and
                    (Read-Box $words @(397, 725, 467, 748)).Contains('1099-G') -and
                    (Read-Box $words @(397, 708, 468, 719)).Contains('December 2026') -and
                    (Read-Box $words @(531, 674, 578, 687)) -ceq 'Copy B'

                if (!$matchesTemplate) {
                    [Console]::Error.WriteLine("$fileName, page $($page.Number): skipped; expected IRS 1099-G Copy B.")
                    continue
                }

                $values = @{}
                foreach ($key in $fieldBoxes.Keys) {
                    $values[$key] = Read-Box $words $fieldBoxes[$key]
                }
            }

            if (@($values.Values | Where-Object { $_ }).Count -eq 0) {
                [Console]::Error.WriteLine("$fileName, page $($page.Number): skipped blank Copy B.")
                continue
            }

            if ($values['f2_1[0]'] -ne '2026' -or [string]::IsNullOrWhiteSpace($values['f2_12[0]'])) {
                throw "Page $($page.Number): expected calendar year 2026 and a recipient name."
            }

            $address = Join-Populated @($values['f2_13[0]'], $values['f2_14[0]']) ' '
            $stateZip = Join-Populated @($values['f2_16[0]'], $values['f2_18[0]']) ' '
            $cityStateZip = Join-Populated @($values['f2_15[0]'], $stateZip) ', '
            [pscustomobject][ordered]@{
                Customer_ID  = [string] $values['f2_19[0]']
                Amount       = [string] $values['f2_28[0]']
                SSN          = [string] $values['f2_11[0]']
                Name         = [string] $values['f2_12[0]']
                Address      = $address
                CityStateZip = $cityStateZip
            }
        }
    }
    finally {
        $pdf.Dispose()
    }
}

function Invoke-1099GExport {
    $temporaryPath = $null
    $currentPdf = $null
    try {
        if ([string]::IsNullOrWhiteSpace($Directory)) {
            $Directory = Select-InputDirectory
            if ([string]::IsNullOrWhiteSpace($Directory)) {
                return 0
            }
        }
        $folder = Get-Item -LiteralPath $Directory
        if ($folder -isnot [IO.DirectoryInfo]) {
            throw "Expected a folder path: $Directory"
        }

        $pdfs = @(Get-ChildItem -LiteralPath $folder.FullName -File -Force |
            Where-Object { $_.Extension -ieq '.pdf' } | Sort-Object Name)
        if ($pdfs.Count -eq 0) {
            [Console]::Error.WriteLine("No PDF files found in: $($folder.FullName)")
            return 2
        }

        $library = Join-Path $PSScriptRoot 'lib'
        foreach ($assembly in Get-ChildItem -LiteralPath $library -Filter 'UglyToad.PdfPig*.dll' -File) {
            [void] [Reflection.Assembly]::LoadFrom($assembly.FullName)
        }

        $outputPath = Join-Path $folder.FullName '2026-1099g.csv'
        $candidatePath = Join-Path $folder.FullName ".2026-1099g-$([guid]::NewGuid().ToString('N')).tmp"
        $stream = [IO.File]::Open($candidatePath, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write)
        $temporaryPath = $candidatePath
        $total = 0
        $writer = $null
        try {
            $writer = [IO.StreamWriter]::new($stream, [Text.UTF8Encoding]::new($true))
            $writer.WriteLine($headers -join ',')
            foreach ($file in $pdfs) {
                $currentPdf = $file.Name
                $before = $total
                Get-1099GRows $file.FullName | ForEach-Object {
                    $writer.WriteLine(($_ | ConvertTo-Csv -NoHeader))
                    $total++
                }
                Write-Host "$($file.Name): $($total - $before) row(s)"
                $currentPdf = $null
            }
        }
        finally {
            if ($null -ne $writer) {
                $writer.Dispose()
            }
            else {
                $stream.Dispose()
            }
        }

        if ($total -eq 0) {
            [Console]::Error.WriteLine('No completed 2026 Form 1099-G Copy B pages found.')
            return 2
        }

        [IO.File]::Move($temporaryPath, $outputPath, $true)
        $temporaryPath = $null
        Write-Host "Exported $total row(s) to $outputPath"
        return 0
    }
    catch {
        $action = if ($null -eq $currentPdf) { 'Export failed' } else { "Could not process $currentPdf" }
        [Console]::Error.WriteLine("$($action): $($_.Exception.Message)")
        return 1
    }
    finally {
        if ($null -ne $temporaryPath) {
            try {
                [IO.File]::Delete($temporaryPath)
            }
            catch {
                [Console]::Error.WriteLine("Could not remove temporary file $temporaryPath.")
            }
        }
    }
}

exit (Invoke-1099GExport)
