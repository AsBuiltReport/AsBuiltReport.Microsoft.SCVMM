function Export-AbrDiagram {
    <#
    .SYNOPSIS
        Function used to build the settings needed to call Export-Diagrammer (Diagrammer.Core)

    .DESCRIPTION
        The Export-AbrDiagram function build the settings needed to call Export-Diagrammer (Diagrammer.Core)
        to export a diagram in PDF, PNG, SVG, or base64 formats using PSgraph.
    .NOTES
        Version:        0.1.2
        Author:         AsBuiltReport Organization
        Twitter:        @AsBuiltReport
        Github:         AsBuiltReport

    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Microsoft.SCVMM
    #>

    # Don't remove this line (Don't touch it!)
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingCmdletAliases', '', Scope = 'Function')]

    [CmdletBinding()]
    param (
        $DiagramObject,
        [string] $MainDiagramLabel = 'Change Me',
        [Parameter(Mandatory = $true)]
        [string] $FileName,
        [string] $Orientation = 'Portrait'
    )

    begin {
        Write-PScriboMessage -Message "EnableDiagrams set to $($Options.EnableDiagrams)."
    }

    process {
        if ($Options.EnableDiagrams) {
            Write-PScriboMessage -Message 'Loading export diagram settings'

            $RootPath = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
            [System.IO.FileInfo]$IconPath = Join-Path $RootPath 'icons'

            $DiagramParams = @{
                'FileName' = $FileName
                'OutputFolderPath' = $OutputFolderPath
                'MainDiagramLabel' = $MainDiagramLabel
                'MainDiagramLabelFontsize' = 28
                'MainDiagramLabelFontname' = 'Segoe UI Black'
                'IconPath' = $IconPath
                'ImagesObj' = $Images
                'LogoName' = 'AsBuiltReport_LOGO'
                'SignatureLogoName' = 'AsBuiltReport_Signature'
                'WaterMarkText' = $Options.DiagramWaterMark
                'Direction' = 'top-to-bottom'
                'EdgeType' = 'spline'
                'EdgeLineWidth' = 3
            }

            # Apply theme-specific colour overrides on top of the defaults.
            if ($DiagramTheme -eq 'Black') {
                $DiagramParams.add('MainGraphBGColor', 'Black')
                $DiagramParams.add('Edgecolor', 'White')
                $DiagramParams.add('Fontcolor', 'White')
                $DiagramParams.add('NodeFontcolor', 'White')
                $DiagramParams.add('WaterMarkColor', 'White')
                $DiagramParams.add('SignatureTableBorderColor', 'Black')
                $DiagramParams.add('SignatureTableBackgroundColor', 'Black')
                $DiagramParams.add('MainDiagramLabelFontcolor', 'White')
                $DiagramParams.add('MainDiagramLabelTableBackgroundColor', 'Black')
                $MainGraphBGColor = 'Black'
                $Edgecolor = 'White'
                $Fontcolor = 'White'
                $NodeFontcolor = 'White'
            } elseif ($DiagramTheme -eq 'Neon') {
                $DiagramParams.add('MainGraphBGColor', 'grey14')
                $DiagramParams.add('Edgecolor', 'gold2')
                $DiagramParams.add('Fontcolor', 'gold2')
                $DiagramParams.add('NodeFontcolor', 'gold2')
                $DiagramParams.add('WaterMarkColor', '#FFD700')
                $DiagramParams.add('SignatureTableBorderColor', 'gold2')
                $DiagramParams.add('SignatureTableBackgroundColor', 'grey14')
                $DiagramParams.add('MainDiagramLabelFontcolor', 'gold2')
                $DiagramParams.add('MainDiagramLabelTableBackgroundColor', 'grey14')
                $MainGraphBGColor = 'grey14'
                $Edgecolor = 'gold2'
                $Fontcolor = 'gold2'
                $NodeFontcolor = 'gold2'
            } else {
                $DiagramParams.add('WaterMarkColor', '#333333')
                $DiagramParams.add('SignatureTableBorderColor', '#71797E')
                $DiagramParams.add('SignatureTableBackgroundColor', 'White')
                $DiagramParams.add('MainDiagramLabelFontcolor', '#565656')
                $DiagramParams.add('MainDiagramLabelTableBackgroundColor', 'White')
                $DiagramParams.add('MainGraphBGColor', 'White')
                $DiagramParams.add('Edgecolor', '#71797E')
                $DiagramParams.add('Fontcolor', '#565656')
                $DiagramParams.add('NodeFontcolor', 'Black')
                $MainGraphBGColor = 'White'
                $Edgecolor = '#71797E'
                $Fontcolor = '#565656'
                $NodeFontcolor = 'Black'
            }

            if ($Options.ExportDiagrams) {
                if (-not $Options.ExportDiagramsFormat) {
                    $DiagramFormat = 'png'
                } else {
                    $DiagramFormat = $Options.ExportDiagramsFormat
                }
                $DiagramParams.Add('Format', $DiagramFormat)
            } else {
                $DiagramParams.Add('Format', 'base64')
            }

            if ($Options.EnableDiagramDebug) {

                $DiagramParams.Add('DraftMode', $True)

            }

            if ($Options.EnableDiagramSignature) {
                $DiagramParams.Add('Signature', $True)
                $DiagramParams.Add('AuthorName', $Options.SignatureAuthorName)
                $DiagramParams.Add('CompanyName', $Options.SignatureCompanyName)
            }

            if ($Options.ExportDiagrams) {
                try {
                    Write-PScriboMessage -Message "Generating $MainDiagramLabel diagram"
                    $Graph = $DiagramObject
                    if ($Graph) {
                        Write-PScriboMessage -Message "Saving $MainDiagramLabel diagram"
                        $Diagram = New-AbrDiagram @DiagramParams -InputObject $Graph
                        if ($Diagram) {
                            foreach ($OutputFormat in $DiagramFormat) {
                                Write-Information -MessageData "Saved '$($FileName).$($OutputFormat)' diagram to '$($OutputFolderPath)'." -InformationAction Continue
                            }
                        }
                    }
                } catch {
                    Write-PScriboMessage -IsWarning -Message "Unable to export the $MainDiagramLabel Diagram: $($_.Exception.Message)"
                }
            }
            try {
                $DiagramParams.Remove('Format')
                $DiagramParams.Add('Format', 'base64')

                $Graph = $DiagramObject
                $Diagram = New-AbrDiagram @DiagramParams -InputObject $Graph
                if ($Diagram) {
                    $BestAspectRatio = Get-BestImageAspectRatio -GraphObj $Diagram -MaxWidth 1000 -MaxHeight 1000
                    Section -Style Heading2 $MainDiagramLabel -Orientation $Orientation {
                        Image -Base64 $Diagram -Text "$MainDiagramLabel" -Width $BestAspectRatio.Width -Height $BestAspectRatio.Height -Align Center
                    }
                }
            } catch {
                Write-PScriboMessage -IsWarning -Message "Unable to generate the $MainDiagramLabel Diagram: $($_.Exception.Message)"
            }
        }
    }

    end {}
}