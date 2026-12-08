#Requires -Modules Pester

$root = Split-Path $PSScriptRoot -Parent
Import-Module (Join-Path $root 'Modules\TriageWatcher.psm1') -Force

Describe 'Liongard workstation lookup' {
    It 'resolves ZHG-LT-1LQ9 and its user into the review facts' {
        $devices = @(
            [pscustomobject]@{ Hostname = 'ZHG-LT-1LQ9'; LastLoginUser = 'jpublic' }
            [pscustomobject]@{ Hostname = 'OTHER-PC'; LastLoginUser = 'someone' }
        )
        $identities = @(
            [pscustomobject]@{ Username = 'jpublic'; DisplayName = 'Jane Public'; FirstName = 'Jane'; LastName = 'Public' }
        )
        $facts = New-TriageWatcherReviewFacts -Mailbox 'a@contoso.com' -TicketId '1917364' -TicketText 'Huntress EDR on ZHG-LT-1LQ9' -Company 'Zilli Hospitality Group' -Days 1 -Note 'Check the host.' -Pulled ([pscustomobject]@{}) -InventoryDevices $devices -InventoryIdentities $identities
        $facts.inventoryNote | Should -Match 'ZHG-LT-1LQ9'
        $facts.inventoryNote | Should -Match 'Jane Public'
        $facts.inventoryNote | Should -Not -Match 'OTHER-PC'
    }

    It 'says a miss was looked up in Liongard and not found' {
        $facts = New-TriageWatcherReviewFacts -Mailbox 'a@contoso.com' -TicketId '2' -TicketText 'Alert on ZHG-LT-1LQ9' -Company 'Zilli' -Days 1 -Note '' -Pulled ([pscustomobject]@{}) -InventoryDevices @() -InventoryIdentities @()
        $facts.inventoryNote | Should -Be 'Liongard: Computer ZHG-LT-1LQ9: Looked up in Liongard and not found.'
    }
}
