# Setup Git and Push to GitHub
Write-Host "Initializing Git..."
git init

Write-Host "Adding files..."
git add .
git commit -m "Project Proposal and Invitations"

Write-Host "Configuring Remote..."
git remote remove origin 2>$null
git remote add origin "https://github.com/ktrdev2020/ProjectStudent2569.git"

Write-Host "Renaming branch..."
git branch -M main

Write-Host "Pushing to GitHub..."
git push -u origin main
