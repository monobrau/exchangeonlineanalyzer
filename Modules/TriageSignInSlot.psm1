# One shared sign-in ceremony for the lab. Downloads and reviews are board rows, not owners of the browser.

$script:TriageInvestigationPhases = @(
    'reading',
    'waiting-for-signin',
    'signing-in',
    'waiting-for-code',
    'downloading',
    'reviewing'
)

function New-TriageSignInSlot {
    $board = [hashtable]::Synchronized(@{})
    return [hashtable]::Synchronized(@{
            Gate        = (New-Object object)
            BoardLock   = (New-Object object)
            Board       = $board
            OwnerTicket = ''
            Cap         = 2
        })
}

function Set-TriageInvestigationPhase {
    param(
        [Parameter(Mandatory)]$Slot,
        [Parameter(Mandatory)][string]$TicketId,
        [string]$Company = '',
        [Parameter(Mandatory)][string]$Phase,
        [string]$Detail = ''
    )
    $id = ($TicketId -replace '\D', '')
    if (-not $id) { throw 'Ticket id is required.' }
    if ($script:TriageInvestigationPhases -notcontains $Phase) { throw "Unknown investigation phase: $Phase" }
    [System.Threading.Monitor]::Enter($Slot.BoardLock)
    try {
        $current = $Slot.Board[$id]
        $company = $Company
        if (-not $company -and $current) { $company = [string]$current.company }
        $Slot.Board[$id] = @{
            ticketId = $id
            company  = [string]$company
            phase    = $Phase
            detail   = [string]$Detail
        }
    }
    finally { [System.Threading.Monitor]::Exit($Slot.BoardLock) }
}

function Get-TriageInvestigationBoard {
    param([Parameter(Mandatory)]$Slot)
    [System.Threading.Monitor]::Enter($Slot.BoardLock)
    try {
        $rows = foreach ($item in @($Slot.Board.Values)) {
            [pscustomobject]@{
                ticketId = [string]$item.ticketId
                company  = [string]$item.company
                phase    = [string]$item.phase
                detail   = [string]$item.detail
            }
        }
        return @($rows | Sort-Object ticketId)
    }
    finally { [System.Threading.Monitor]::Exit($Slot.BoardLock) }
}

function Complete-TriageInvestigation {
    param(
        [Parameter(Mandatory)]$Slot,
        [Parameter(Mandatory)][string]$TicketId
    )
    $id = ($TicketId -replace '\D', '')
    [System.Threading.Monitor]::Enter($Slot.BoardLock)
    try { if ($id -and $Slot.Board.Contains($id)) { $Slot.Board.Remove($id) } }
    finally { [System.Threading.Monitor]::Exit($Slot.BoardLock) }
}

function Test-TriageInvestigationRoom {
    param([Parameter(Mandatory)]$Slot)
    return (@(Get-TriageInvestigationBoard -Slot $Slot).Count -lt [int]$Slot.Cap)
}

function Enter-TriageSignInSlot {
    param(
        [Parameter(Mandatory)]$Slot,
        [Parameter(Mandatory)][string]$TicketId,
        [string]$Company = ''
    )
    $id = ($TicketId -replace '\D', '')
    if (-not $id) { throw 'Ticket id is required.' }
    Set-TriageInvestigationPhase -Slot $Slot -TicketId $id -Company $Company -Phase 'waiting-for-signin' -Detail 'Waiting for the shared sign-in browser.'
    [System.Threading.Monitor]::Enter($Slot.Gate)
    $Slot.OwnerTicket = $id
    Set-TriageInvestigationPhase -Slot $Slot -TicketId $id -Company $Company -Phase 'signing-in' -Detail 'Signing in with the Keeper account.'
}

function Exit-TriageSignInSlot {
    param(
        [Parameter(Mandatory)]$Slot,
        [Parameter(Mandatory)][string]$TicketId
    )
    $id = ($TicketId -replace '\D', '')
    try {
        if ([string]$Slot.OwnerTicket -eq $id) { $Slot.OwnerTicket = '' }
    }
    finally { [System.Threading.Monitor]::Exit($Slot.Gate) }
}

function Test-TriageSignInBusy {
    param([Parameter(Mandatory)]$Slot)
    return -not [string]::IsNullOrWhiteSpace([string]$Slot.OwnerTicket)
}

function Test-TriageOtherWorkAllowsSignIn {
    param(
        [Parameter(Mandatory)]$Slot,
        [Parameter(Mandatory)][string]$TicketId
    )
    $id = ($TicketId -replace '\D', '')
    $owner = [string]$Slot.OwnerTicket
    if ($owner -and $owner -ne $id) { return $false }
    return $true
}

function Invoke-TriageSignInCeremony {
    param(
        [Parameter(Mandatory)]$Slot,
        [Parameter(Mandatory)][string]$TicketId,
        [string]$Company = '',
        [Parameter(Mandatory)][scriptblock]$Ceremony
    )
    Enter-TriageSignInSlot -Slot $Slot -TicketId $TicketId -Company $Company
    try { return (& $Ceremony) }
    finally { Exit-TriageSignInSlot -Slot $Slot -TicketId $TicketId }
}

Export-ModuleMember -Function New-TriageSignInSlot, Set-TriageInvestigationPhase, Get-TriageInvestigationBoard, Complete-TriageInvestigation, Test-TriageInvestigationRoom, Enter-TriageSignInSlot, Exit-TriageSignInSlot, Test-TriageSignInBusy, Test-TriageOtherWorkAllowsSignIn, Invoke-TriageSignInCeremony
