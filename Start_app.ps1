# Aller à la racine du lecteur
cd \
Start-Sleep -Seconds 1

# Entrer dans le dossier du projet
cd .\projet_tdb\
Start-Sleep -Seconds 1

# Activer l'environnement virtuel
Write-Host "Activation de l'environnement virtuel..." -ForegroundColor Cyan
.\venv\Scripts\Activate.ps1
Start-Sleep -Seconds 2

# Lancer l'application Python
Write-Host "Lancement de l'application..." -ForegroundColor Green
python app.py