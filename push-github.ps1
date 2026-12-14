# Push Kenway acceptance project to GitHub
# Run this in PowerShell, not cmd.exe
Set-Location "c:\Users\22622\Desktop\Kenway\签收单\server"
Write-Host "Pushing to https://github.com/Nana-Huo/kenway-acceptance.git ..."
git push -u origin main
Write-Host "Done. If browser login pops up, log in with Nana-Huo account."
Write-Host ""
Write-Host "Then go to https://dashboard.render.com -> New+ -> Web Service"
Write-Host "Select repo kenway-acceptance -> Create Web Service"
