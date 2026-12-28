#Requires -Version 5.1
# Registers the DocumentsMCP task: starts the HTTP server at sign-in, with no window. Running it again replaces the
# server that is already running. No administrator rights needed.
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$name = 'DocumentsMCP'
$python = Join-Path $PSScriptRoot '.venv\Scripts\pythonw.exe'
if (-not (Test-Path -LiteralPath $python)) { throw "Not found: $python. Create .venv first." }
$user = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name

$task = @{
    Action      = New-ScheduledTaskAction -Execute $python -Argument '-m documents_mcp.http_server --replace' -WorkingDirectory $PSScriptRoot
    Trigger     = New-ScheduledTaskTrigger -AtLogOn -User $user
    Principal   = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Limited
    Settings    = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -ExecutionTimeLimit ([TimeSpan]::Zero) -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 1)
    Description = 'Documents MCP server on 127.0.0.1:8892.'
}
Register-ScheduledTask -TaskName $name @task -Force | Out-Null

# PowerShell 5.1 cannot set these two, so edit the task's XML. Author must come before Description.
[xml]$xml = Export-ScheduledTask -TaskName $name
$ns = $xml.DocumentElement.NamespaceURI
$info = $xml.Task.RegistrationInfo
$author = $info.GetElementsByTagName('Author', $ns) | Select-Object -First 1
if ($null -eq $author) {
    $author = $xml.CreateElement('Author', $ns)
    [void]$info.InsertBefore($author, ($info.GetElementsByTagName('Description', $ns) | Select-Object -First 1))
}
$author.InnerText = '_Nick'
$settings = $xml.Task.Settings
$policy = $settings.GetElementsByTagName('MultipleInstancesPolicy', $ns) | Select-Object -First 1
if ($null -eq $policy) {
    $policy = $xml.CreateElement('MultipleInstancesPolicy', $ns)
    [void]$settings.PrependChild($policy)
}
$policy.InnerText = 'StopExisting'
Register-ScheduledTask -TaskName $name -Xml $xml.OuterXml -Force | Out-Null

[xml]$check = Export-ScheduledTask -TaskName $name
"Registered $name. Author: $($check.Task.RegistrationInfo.Author). If already running: $($check.Task.Settings.MultipleInstancesPolicy)."
