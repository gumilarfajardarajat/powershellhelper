$username = "YOUR USERNAME"
$password = ConvertTo-SecureString "YOUR PASSWORD" -AsPlainText -Force
$cred = New-Object System.Management.Automation.PSCredential ($username, $password)
$server = "YOUR SERVER NAME"


Invoke-Command -ComputerName $server -Credential $cred -ScriptBlock {
    Import-Module WebAdministration
    $pools = @("IntegratedPortal.HR.ContractSystem", "myTree.Service.ContractSystemAPI")

    foreach ($pool in $pools) {
        # Restart-WebAppPool -Name $pool
        Get-WebAppPoolState -Name $pool
    }
}

# Invoke-Command -ComputerName $server -Credential $cred -ScriptBlock {
    # Import-Module WebAdministration
    # Get-ChildItem IIS:\AppPools | Select-Object Name, State
# }