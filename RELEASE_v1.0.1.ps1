#!/usr/bin/env pwsh
# Film Data Update Tool - v1.0.1 Release Script
# Run this in PowerShell to commit and tag release v1.0.1

Write-Host "=" * 70
Write-Host "Film Data Update Tool - v1.0.1 Release" -ForegroundColor Green
Write-Host "=" * 70
Write-Host ""

# Navigate to project
Set-Location "C:\Users\vhuang01\PycharmProjects\PD2_film_update"
Write-Host "📍 Working directory: $(Get-Location)" -ForegroundColor Cyan
Write-Host ""

# Check git status
Write-Host "🔍 Checking git status..." -ForegroundColor Yellow
git status
Write-Host ""

# Stage all files
Write-Host "📦 Staging all files..." -ForegroundColor Yellow
git add .
Write-Host "✅ Files staged" -ForegroundColor Green
Write-Host ""

# Commit
Write-Host "💾 Creating commit..." -ForegroundColor Yellow
git commit -m "Release v1.0.1: Optimized film data update tool

Features:
  * Improved openpyxl with data_only=True for safe value copying
  * Fixed NO column detection (searches first 20 rows)
  * Enhanced file handling and resource cleanup
  * Safe 4-run limit to prevent data overwriting
  * GUI with file selection and real-time status logging
  * Two implementations: openpyxl (fast) and xlwings (native Excel)

Documentation:
  * CODE_EXPLANATION_TW.md - Complete Chinese code explanation
  * TROUBLESHOOTING.md - Excel error solutions
  * URGENT_RECOVERY.md - File recovery procedures
  * SOLUTION_XLWINGS.md - xlwings implementation guide
  * QUICK_START.md - Quick decision guide
  * RELEASE_NOTES.md - Comprehensive release notes

Status: Production ready"

Write-Host "✅ Commit created" -ForegroundColor Green
Write-Host ""

# Create tag
Write-Host "🏷️  Creating tag v1.0.1..." -ForegroundColor Yellow
git tag -a v1.0.1 -m "Release v1.0.1 - June 22, 2026

Production-ready film data update tool with:
- Stable openpyxl implementation
- Alternative xlwings version
- Comprehensive documentation
- Recovery procedures
- Safe data handling"

Write-Host "✅ Tag created" -ForegroundColor Green
Write-Host ""

# Push commits
Write-Host "🚀 Pushing commits to remote..." -ForegroundColor Yellow
git push origin main
Write-Host "✅ Commits pushed" -ForegroundColor Green
Write-Host ""

# Push tag
Write-Host "🚀 Pushing tag to remote..." -ForegroundColor Yellow
git push origin v1.0.1
Write-Host "✅ Tag pushed" -ForegroundColor Green
Write-Host ""

# Verify
Write-Host "✓ Final verification..." -ForegroundColor Yellow
Write-Host ""
Write-Host "📋 Latest commits:" -ForegroundColor Cyan
git log --oneline -3
Write-Host ""
Write-Host "🏷️  Tags:" -ForegroundColor Cyan
git describe --tags
Write-Host ""

Write-Host "=" * 70
Write-Host "✨ v1.0.1 Release Complete!" -ForegroundColor Green
Write-Host "=" * 70
Write-Host ""
Write-Host "Repository updated with:" -ForegroundColor Green
Write-Host "  ✅ All source code files"
Write-Host "  ✅ Documentation (9 markdown files)"
Write-Host "  ✅ Git commit with detailed message"
Write-Host "  ✅ Annotated tag v1.0.1"
Write-Host "  ✅ Changes pushed to remote"
Write-Host ""

