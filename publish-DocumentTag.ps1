# Publish this Azure Functions app to the DocumentTag Function App
# Usage: Run this from the project root in PowerShell.

Write-Host "Stopping local function host if running..."
# Ensure the local host is not running before publish
# If you want, stop any local func host session manually first.

Write-Host "Publishing release build..."
dotnet publish --configuration Release /property:GenerateFullPaths=true /consoleloggerparameters:NoSummary

Write-Host "Publishing to Azure Function App 'DocumentTag'..."
func azure functionapp publish DocumentTag
