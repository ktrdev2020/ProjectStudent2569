# Update changes to GitHub
Write-Host "Checking status..."
git status

Write-Host "Adding all files..."
git add .

Write-Host "Committing changes..."
git commit -m "Update: Add README.md and documentation"

Write-Host "Pushing to GitHub..."
git push origin main

Write-Host "Done!"
