$TargetUser = Read-Host "Enter username to search for"

if ([string]::IsNullOrWhiteSpace($TargetUser)) {
    Write-Host "No username entered. Exiting." -ForegroundColor Yellow
    exit
}

$Brokers = @("rdbroker1.shastahealth.org","rdbroker2.shastahealth.org")

foreach ($Broker in $Brokers) {
Get-RDUserSession -ConnectionBroker $Broker |
    Where-Object {$_.UserName -eq $TargetUser} |
    Select-Object @{
        Name = 'Broker'
        Expression = {$Broker}
    },UserName, HostServer,SessionState, CollectionName
}