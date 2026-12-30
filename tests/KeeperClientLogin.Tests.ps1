#Requires -Version 5.1
#Requires -Modules Pester

$modulePath = Join-Path (Split-Path $PSScriptRoot -Parent) 'Modules\KeeperClientLogin.psm1'
Import-Module $modulePath -Force

BeforeAll {
    Import-Module (Join-Path (Split-Path $PSScriptRoot -Parent) 'Modules\ConnectWiseManage.psm1') -Force
    function New-KeeperRow {
        param([string]$Uid, [string]$Title, [string]$Folder, [string]$Login = 'admin@contoso.com')
        [pscustomobject]@{ uid = $Uid; title = $Title; folder = $Folder; login = $Login }
    }
}

Describe 'Keeper client login' {
    It 'uses the River Run record under the client and skips Global Admin' {
        $decision = Select-KeeperClientLogin -ClientName 'Contoso LLC' -Records @(
            (New-KeeperRow 'rr' 'M365 rradmin' 'Contoso'),
            (New-KeeperRow 'ga' '365 Global Admin' 'Contoso')
        )
        $decision.status | Should -Be 'selected'
        $decision.source | Should -Be 'river-run'
        $decision.recordUid | Should -Be 'rr'
    }

    It 'matches riverrun, rrc, and rr admin titles' {
        foreach ($title in @('365 RiverRun', 'M365 RRC', 'Office 365 RR Admin', 'Microsoft 365 River Run')) {
            $decision = Select-KeeperClientLogin -ClientName 'Contoso' -Records @(
                (New-KeeperRow 'one' $title 'Contoso')
            )
            $decision.status | Should -Be 'selected'
            $decision.kind | Should -Be 'river-run'
        }
    }

    It 'uses a River Run subfolder when the record title is generic' {
        $decision = Select-KeeperClientLogin -ClientName 'Contoso' -Records @(
            (New-KeeperRow 'one' 'Mailbox' 'Contoso/365 River Run')
        )
        $decision.status | Should -Be 'selected'
        $decision.kind | Should -Be 'river-run'
    }

    It 'falls back to the one Global Admin record' {
        $decision = Select-KeeperClientLogin -ClientName 'Contoso' -Records @(
            (New-KeeperRow 'ga' 'Office 365 Admin' 'Contoso' 'ga@contoso.com')
        )
        $decision.status | Should -Be 'selected'
        $decision.source | Should -Be 'global-admin'
        $decision.login | Should -Be 'ga@contoso.com'
    }

    It 'does not auto-use a break-glass River Run record' {
        $decision = Select-KeeperClientLogin -ClientName 'Contoso' -Records @(
            (New-KeeperRow 'bg' 'Microsoft 365 River Run Break Glass' 'Contoso'),
            (New-KeeperRow 'ga' 'O365 Admin' 'Contoso')
        )
        $decision.status | Should -Be 'selected'
        $decision.recordUid | Should -Be 'ga'
    }

    It 'asks when the only admin records are break-glass' {
        $decision = Select-KeeperClientLogin -ClientName 'Contoso' -Records @(
            (New-KeeperRow 'bg' 'Microsoft 365 Break Glass' 'Contoso')
        )
        $decision.status | Should -Be 'choose'
        $decision.reason | Should -Match 'break-glass'
    }

    It 'asks when several River Run records match' {
        $decision = Select-KeeperClientLogin -ClientName 'Contoso' -Records @(
            (New-KeeperRow 'a' 'M365 rradmin' 'Contoso'),
            (New-KeeperRow 'b' '365 RRC' 'Contoso')
        )
        $decision.status | Should -Be 'choose'
        @($decision.choices).Count | Should -Be 2
    }

    It 'reuses the record that already signed in' {
        $decision = Select-KeeperClientLogin -ClientName 'Contoso' -PreferredUid 'ga' -Records @(
            (New-KeeperRow 'rr' 'M365 rradmin' 'Contoso'),
            (New-KeeperRow 'ga' '365 Global Admin' 'Contoso')
        )
        $decision.status | Should -Be 'selected'
        $decision.source | Should -Be 'remembered'
        $decision.recordUid | Should -Be 'ga'
    }

    It 'asks when two client folders match and no login has succeeded yet' {
        $decision = Select-KeeperClientLogin -ClientName 'Contoso' -Records @(
            (New-KeeperRow 'east' 'M365 rradmin' 'Contoso East'),
            (New-KeeperRow 'west' 'M365 rradmin' 'Contoso West')
        )
        $decision.status | Should -Be 'choose'
        $decision.reason | Should -Match 'folder'
    }

    It 'ignores another client and a title that only looks a little like rrc' {
        $decision = Select-KeeperClientLogin -ClientName 'Contoso' -Records @(
            (New-KeeperRow 'other' 'M365 rradmin' 'Fabrikam' 'admin@fabrikam.com'),
            (New-KeeperRow 'nope' 'Corrective action' 'Contoso'),
            (New-KeeperRow 'firewall' 'FortiGate River Run Account' 'Contoso')
        )
        $decision.status | Should -Be 'none'
    }

    It 'uses an Office 365 record under the client when no River Run 365 record exists' {
        $decision = Select-KeeperClientLogin -ClientName 'Contoso' -Records @(
            (New-KeeperRow 'fw' 'FortiGate River Run Account' 'Contoso'),
            (New-KeeperRow 'o365' 'Office365 Admin' 'Contoso' 'admin@contoso.com')
        )
        $decision.status | Should -Be 'selected'
        $decision.source | Should -Be 'global-admin'
        $decision.recordUid | Should -Be 'o365'
    }

    It 'matches a Northwind Mutual OBA folder from the company name and skips user mailboxes' {
        $decision = Select-KeeperClientLogin -ClientName 'Contoso Benefits Consulting' -Records @(
            (New-KeeperRow 'admin' 'Microsoft 365 Admin' 'Contoso Client 2' 'admin@example.com'),
            (New-KeeperRow 'user' 'Alex Wilber' 'Contoso Client 2/Office 365 Users' 'ricky@example.com'),
            (New-KeeperRow 'blank' 'Office 365 Admin' 'Contoso Client 2' '')
        )
        $decision.status | Should -Be 'selected'
        $decision.recordUid | Should -Be 'admin'
        $missingPassword = Select-KeeperClientLogin -ClientName 'Contoso' -Records @(
            [pscustomobject]@{ uid = 'empty'; title = 'Office 365 Admin'; folder = 'Contoso'; login = 'admin@contoso.com'; hasPassword = $false }
        )
        $missingPassword.status | Should -Be 'none'
        $missingTotp = Select-KeeperClientLogin -ClientName 'Contoso' -Records @(
            [pscustomobject]@{ uid = 'nototp'; title = 'Office 365 Admin'; folder = 'Contoso'; login = 'admin@contoso.com'; hasPassword = $true; hasTotp = $false }
        )
        $missingTotp.status | Should -Be 'none'
        $coho = Select-KeeperClientLogin -ClientName 'The Coho Group' -Records @(
            (New-KeeperRow 'coho' '365 Migration Admin' 'Contoso Client 4' 'admin@example.com')
        )
        $coho.status | Should -Be 'selected'
        $coho.recordUid | Should -Be 'coho'
        $cbc = Select-KeeperClientLogin -ClientName 'CBC' -Records @(
            (New-KeeperRow 'admin' 'Microsoft 365 Admin' 'Contoso Client 2' 'admin@example.com'),
            (New-KeeperRow 'user' 'Alex Wilber' 'Contoso Client 2/Office 365 Users' 'ricky@example.com')
        )
        $cbc.status | Should -Be 'selected'
        $cbc.recordUid | Should -Be 'admin'
    }

    It 'uses the record the user picked' {
        $decision = Select-KeeperClientLogin -ClientName 'Contoso' -SelectedUid 'b' -Records @(
            (New-KeeperRow 'a' 'M365 rradmin' 'Contoso'),
            (New-KeeperRow 'b' '365 RRC' 'Contoso')
        )
        $decision.status | Should -Be 'selected'
        $decision.source | Should -Be 'chosen'
        $decision.recordUid | Should -Be 'b'
    }

    It 'matches each Graph app client name to its 365 record' {
        $rows = @(Resolve-KeeperNamedLogins -ClientNames @('Contoso', 'Fabrikam') -Records @(
            (New-KeeperRow 'c' 'Office 365 Admin' 'Contoso' 'admin@contoso.com'),
            (New-KeeperRow 'f' 'M365 rradmin' 'Fabrikam' 'rr@fabrikam.com'),
            (New-KeeperRow 'fw' 'FortiGate River Run Account' 'Contoso')
        ) -Settings @{})
        $contoso = @($rows | Where-Object { $_.client -eq 'Contoso' })[0]
        $fabrikam = @($rows | Where-Object { $_.client -eq 'Fabrikam' })[0]
        $contoso.status | Should -Be 'selected'
        $contoso.recordUid | Should -Be 'c'
        $contoso.login | Should -Be 'admin@contoso.com'
        $fabrikam.recordUid | Should -Be 'f'
    }

    It 'keeps a sure rule match without asking Hatz' {
        $decision = Select-KeeperClientLogin -ClientName 'Contoso' -Records @(
            (New-KeeperRow 'rr' 'M365 rradmin' 'Contoso')
        )
        $result = Complete-KeeperLoginWithHatz -Decision $decision -ClientName 'Contoso' -Request { throw 'Hatz should not be asked' }
        $result.status | Should -Be 'selected'
        $result.source | Should -Be 'river-run'
        $result.recordUid | Should -Be 'rr'
    }

    It 'uses a confident Hatz pick from the choices and ignores any other id' {
        $records = @(
            (New-KeeperRow 'rr' 'M365 rradmin' 'Contoso' 'rr@contoso.com'),
            (New-KeeperRow 'rr2' 'Office 365 RR Admin' 'Contoso' 'rr2@contoso.com')
        )
        $decision = Select-KeeperClientLogin -ClientName 'Contoso' -Records $records
        $decision.status | Should -Be 'choose'
        $picked = Complete-KeeperLoginWithHatz -Decision $decision -ClientName 'Contoso' -Request { '{"recordUid":"rr2","confident":true}' }
        $picked.status | Should -Be 'selected'
        $picked.source | Should -Be 'hatz'
        $picked.recordUid | Should -Be 'rr2'
        $unsure = Complete-KeeperLoginWithHatz -Decision $decision -ClientName 'Contoso' -Request { '{"recordUid":"rr2","confident":false}' }
        $unsure.status | Should -Be 'choose'
        $invented = Complete-KeeperLoginWithHatz -Decision $decision -ClientName 'Contoso' -Request { '{"recordUid":"other","confident":true}' }
        $invented.status | Should -Be 'choose'
        $failed = Complete-KeeperLoginWithHatz -Decision $decision -ClientName 'Contoso' -Request { throw 'hatz down' }
        $failed.status | Should -Be 'choose'
    }

    It 'lets Hatz match a company named in the ticket when the client name does not' {
        $records = @(
            (New-KeeperRow 'coho' '365 Migration Admin' 'Contoso Client 2' 'admin@example.com'),
            (New-KeeperRow 'other' 'Office 365 Admin' 'Fabrikam' 'admin@fabrikam.com')
        )
        $decision = Select-KeeperClientLogin -ClientName 'Northwind Mutual' -Records $records
        $decision.status | Should -Be 'none'
        $result = Complete-KeeperLoginWithHatz -Decision $decision -ClientName 'Northwind Mutual' -TicketText 'Contoso Benefits Consulting mailbox issue' -Records $records -Request { '{"recordUid":"coho","confident":true}' }
        $result.status | Should -Be 'selected'
        $result.source | Should -Be 'hatz'
        $result.recordUid | Should -Be 'coho'
    }

    It 'matches a renamed company to the old Keeper folder and skips an unrelated company' {
        $companies = @(
            [pscustomobject]@{
                id         = 41539
                name       = 'Contoso Fab'
                identifier = 'ContosoFab'
                site       = [pscustomobject]@{ name = 'Main' }
                sites      = @([pscustomobject]@{ name = 'Main' }; [pscustomobject]@{ name = 'Hutch' })
                customFields = @(
                    [pscustomobject]@{ caption = 'Former Name'; value = 'Fabrikamfab' }
                    [pscustomobject]@{ caption = 'Client Health Rating'; value = '4' }
                )
            }
            [pscustomobject]@{
                id         = 50
                name       = 'Contoso LLC'
                identifier = 'Contoso'
                customFields = @([pscustomobject]@{ caption = 'Former Name'; value = 'Northwind Traders' })
            }
        )
        $aliases = @(Get-ConnectWiseManageCompanyAliases -CompanyName 'Contoso Fab' -Companies $companies)
        $aliases | Should -Contain 'Fabrikamfab'
        $aliases | Should -Contain 'ContosoFab'
        $byIdentifier = @(Get-ConnectWiseManageCompanyAliases -CompanyName 'Contoso Fab' -Companies @(
            [pscustomobject]@{ id = 41539; name = 'Contoso Fab'; identifier = 'Fabrikamfab'; site = [pscustomobject]@{ name = 'Main' } }
            [pscustomobject]@{ id = 50; name = 'Contoso LLC'; identifier = 'Contoso' }
        ))
        $byIdentifier | Should -Contain 'Fabrikamfab'
        $byIdentifier | Should -Not -Contain 'Contoso'
        $aliases | Should -Not -Contain 'Main'
        $aliases | Should -Not -Contain 'Hutch'
        $aliases | Should -Not -Contain 'Contoso'
        $aliases | Should -Not -Contain 'Northwind Traders'
        $decision = Select-KeeperClientLogin -ClientName 'Contoso Fab' -AliasNames $aliases -Records @(
            (New-KeeperRow 'old' 'Office 365 Admin' 'Fabrikamfab' 'admin@example.com'),
            (New-KeeperRow 'other' 'Office 365 Admin' 'Contoso' 'admin@contoso.com'),
            (New-KeeperRow 'north' 'Office 365 Admin' 'Northwind Traders' 'admin@northwind.com')
        )
        $decision.status | Should -Be 'selected'
        $decision.recordUid | Should -Be 'old'
        $glass = Select-KeeperClientLogin -ClientName 'Contoso Fab' -AliasNames $aliases -Records @(
            (New-KeeperRow 'glass' '365 Break Glass' 'Fabrikamfab' 'admin@example.com')
        )
        $glass.status | Should -Be 'choose'
        $missingTotp = Select-KeeperClientLogin -ClientName 'Contoso Fab' -AliasNames $aliases -Records @(
            [pscustomobject]@{ uid = 'nototp'; title = 'Office 365 Admin'; folder = 'Fabrikamfab'; login = 'admin@example.com'; hasPassword = $true; hasTotp = $false }
        )
        $missingTotp.status | Should -Be 'none'
    }

    It 'matches the current company name and the former name written on the Keeper folder' {
        $decision = Select-KeeperClientLogin -ClientName 'Contoso Fabrication, Inc.' -Records @(
            (New-KeeperRow 'rr' 'M365 rradmin' 'Contoso Fabrication (formerly Fabrikam Fabrication)' 'rr@example.com'),
            (New-KeeperRow 'other' 'Office 365 Admin' 'Contoso' 'admin@contoso.com')
        )
        $decision.status | Should -Be 'selected'
        $decision.recordUid | Should -Be 'rr'
        $former = Select-KeeperClientLogin -ClientName 'Fabrikam Fabrication' -Records @(
            (New-KeeperRow 'rr' 'M365 rradmin' 'Contoso Fabrication (formerly Fabrikam Fabrication)' 'rr@example.com'),
            (New-KeeperRow 'other' 'Office 365 Admin' 'Contoso' 'admin@contoso.com')
        )
        $former.status | Should -Be 'selected'
        $former.recordUid | Should -Be 'rr'
        $notInvented = Select-KeeperClientLogin -ClientName 'Contoso Fabrication, Inc.' -AliasNames @('FabrikamFabricationInc') -Records @(
            (New-KeeperRow 'short' 'Office 365 Admin' 'Fabrikamfab' 'admin@example.com')
        )
        $notInvented.status | Should -Be 'none'
    }

    It 'matches Manage company Fabrikam and Northwind to the Keeper law-office folder' {
        $records = @(
            (New-KeeperRow 'ga' 'Office365 Admin' 'Fabrikam & Northwind Law Office' 'admin@example.com'),
            (New-KeeperRow 'box' 'Office 365 Mailbox Tenant' 'Fabrikam & Northwind Law Office' 'box@example.com'),
            (New-KeeperRow 'kim' 'O365 admin' 'Kim Contoso Client 8' 'kim@example.com')
        )
        $northwind = Select-KeeperClientLogin -ClientName 'Fabrikam and Northwind' -Records $records
        $northwind.status | Should -Be 'choose'
        @($northwind.choices | ForEach-Object { $_.recordUid }) | Should -Contain 'ga'
        @($northwind.choices | ForEach-Object { $_.recordUid }) | Should -Not -Contain 'kim'
        $law = Select-KeeperClientLogin -ClientName 'Contoso Client 8' -Records $records
        $law.status | Should -Be 'choose'
        @($law.choices | ForEach-Object { $_.recordUid }) | Should -Contain 'box'
        @($law.choices | ForEach-Object { $_.recordUid }) | Should -Not -Contain 'kim'
        $chosen = Select-KeeperClientLogin -ClientName 'Contoso Client 8' -Records $records -PreferredUid 'box'
        $chosen.status | Should -Be 'selected'
        $chosen.source | Should -Be 'remembered'
        $chosen.recordUid | Should -Be 'box'
    }

    It 'matches a ticket client that has no Graph app by the mailbox domain' {
        $records = @(
            (New-KeeperRow 'hall' 'Office 365 River Run Admin' 'Proseware Motors' 'rruser3@example.com'),
            (New-KeeperRow 'img' 'Microsoft 365 River Run' 'Contoso Client 10' 'rrcuser2@example.com'),
            (New-KeeperRow 'other' 'Microsoft 365 River Run' 'Contoso' 'rradmin@contoso.onmicrosoft.com')
        )
        $text = 'Alert for user33@example.com and user3@example.com. Tenant user2@example.com.'
        $domains = @(InModuleScope KeeperClientLogin -Parameters @{ Text = $text } {
            Get-KeeperTicketDomainNames -TicketText $Text
        })
        $domains | Should -Contain 'prosewaremotors.com'
        $domains | Should -Contain 'litwareimaging.onmicrosoft.com'
        $domains | Should -Not -Contain 'outlook.com'
        $hall = Select-KeeperClientLogin -ClientName 'Unrelated Holdings' -AliasNames $domains -Records $records
        $hall.status | Should -Be 'choose'
        @($hall.choices | ForEach-Object { $_.recordUid }) | Should -Contain 'hall'
        @($hall.choices | ForEach-Object { $_.recordUid }) | Should -Contain 'img'
        @($hall.choices | ForEach-Object { $_.recordUid }) | Should -Not -Contain 'other'
        $one = Select-KeeperClientLogin -ClientName 'Unrelated Holdings' -AliasNames @('prosewaremotors.com') -Records $records
        $one.status | Should -Be 'selected'
        $one.recordUid | Should -Be 'hall'
    }

    It 'searches folders for part of the client name and skips a different company that shares one word' {
        $records = @(
            (New-KeeperRow 'law' 'Microsoft 365 River Run' 'Adventure & Tailspin' 'user30@example.com'),
            (New-KeeperRow 'other' 'Microsoft 365 River Run' 'Contoso' 'rradmin@contoso.onmicrosoft.com'),
            (New-KeeperRow 'jel' 'Microsoft 365 River Run' 'Contoso Client 6' 'rr@jel.example'),
            (New-KeeperRow 'litware' 'Office 365 Admin' 'Village of Litware Police Department' 'user23@example.com')
        )
        $rows = @(Resolve-KeeperNamedLogins -ClientNames @(
                'Adventure, Tailspin & Wingtip',
                'Fabrikam Manufacturing',
                'Village of Proseware'
            ) -Records $records -Settings @{})
        $law = @($rows | Where-Object { $_.client -eq 'Adventure, Tailspin & Wingtip' })[0]
        $mega = @($rows | Where-Object { $_.client -eq 'Fabrikam Manufacturing' })[0]
        $proseware = @($rows | Where-Object { $_.client -eq 'Village of Proseware' })[0]
        $law.status | Should -Be 'selected'
        $law.recordUid | Should -Be 'law'
        $mega.status | Should -Be 'none'
        $proseware.status | Should -Be 'none'
    }

    It 'matches the login domain or onmicrosoft tenant when the Keeper folder uses another name' {
        $records = @(
            (New-KeeperRow 'hall' 'Office 365 River Run Admin' 'Proseware Motors' 'rruser3@example.com'),
            (New-KeeperRow 'img' 'Microsoft 365 River Run' 'Contoso Client 10' 'rrcuser2@example.com'),
            (New-KeeperRow 'hatz' 'Microsoft 365 River Run' 'Contoso Diesel of North America Inc.' 'user29@example.com'),
            (New-KeeperRow 'wingtip' 'Microsoft 365 River Run' 'Contoso Client 9' 'user26@example.com'),
            (New-KeeperRow 'tailspin' 'Microsoft 365 River Run' 'Contoso Client 9' 'user27@example.com'),
            (New-KeeperRow 'other' 'Microsoft 365 River Run' 'Contoso' 'rradmin@contoso.onmicrosoft.com'),
            (New-KeeperRow 'proseware' 'Office 365 Admin' 'Village of Litware Police Department' 'user23@example.com')
        )
        $rows = @(Resolve-KeeperNamedLogins -ClientNames @(
                'prosewaremotors.com',
                'Litware Imaging',
                'Contoso Diesel of North America I',
                'Wingtip Toys Executive Search',
                'Tailspin Toys',
                'Village of Proseware'
            ) -Records $records -Settings @{})
        $hall = @($rows | Where-Object { $_.client -eq 'prosewaremotors.com' })[0]
        $img = @($rows | Where-Object { $_.client -eq 'Litware Imaging' })[0]
        $hatz = @($rows | Where-Object { $_.client -eq 'Contoso Diesel of North America I' })[0]
        $wingtip = @($rows | Where-Object { $_.client -eq 'Wingtip Toys Executive Search' })[0]
        $tailspin = @($rows | Where-Object { $_.client -eq 'Tailspin Toys' })[0]
        $proseware = @($rows | Where-Object { $_.client -eq 'Village of Proseware' })[0]
        $hall.status | Should -Be 'selected'
        $hall.recordUid | Should -Be 'hall'
        $img.status | Should -Be 'selected'
        $img.recordUid | Should -Be 'img'
        $hatz.status | Should -Be 'selected'
        $hatz.recordUid | Should -Be 'hatz'
        $wingtip.status | Should -Be 'selected'
        $wingtip.recordUid | Should -Be 'wingtip'
        $tailspin.status | Should -Be 'selected'
        $tailspin.recordUid | Should -Be 'tailspin'
        $proseware.status | Should -Be 'none'
        @($img.choices + $wingtip.choices + $tailspin.choices | ForEach-Object { $_.recordUid }) | Should -Not -Contain 'other'
    }

    It 'finds python3 on Linux when there is no py launcher, and only py on Windows' {
        InModuleScope KeeperClientLogin {
            Mock Get-Command { $null } -ParameterFilter { $Name -contains 'py' }
            Mock Get-Command { [pscustomobject]@{ Name = 'python3'; Source = '/usr/bin/python3' } } -ParameterFilter { $Name -contains 'python3' }
            Mock Get-Command { [pscustomobject]@{ Name = 'python'; Source = '/usr/bin/python' } } -ParameterFilter { $Name -contains 'python' }
            (Get-KeeperPython -OnWindows $false).Source | Should -Be '/usr/bin/python3'
            Get-KeeperPython -OnWindows $true | Should -BeNullOrEmpty
        }
    }
}
