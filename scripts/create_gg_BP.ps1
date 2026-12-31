
Import-Module ActiveDirectory

$groupes = Import-Csv "C:\Temp\create_gg_BP.csv" -Delimiter ";"
$logPath = "C:\Temp\log_creation_groupes_AD.log"

"--- Journal de création des groupes AD - $(Get-Date) ---" |
    Out-File $logPath -Encoding UTF8

foreach ($groupe in $groupes) {

    # Vérification que le champ Name est renseigné
    if (![string]::IsNullOrWhiteSpace($groupe.Name)) {

        try {

            # Création du groupe dans l'AD
            New-ADGroup `
                -Name $groupe.Name `
                -GroupScope Global `
                -GroupCategory Security `
                -SamAccountName $groupe.Name `
                -DisplayName $groupe.Name `
                -Path "OU=Applications,OU=securité,OU=Groupes,OU=AEGIDE UTIL. SIEGES,DC=aegide,DC=local" `
                -Description "Groupe de sécurité global : $($groupe.Description)" `
                -ErrorAction Stop

            $msg = "✅ Groupe AD créé : $($groupe.Name)"

            Write-Host $msg
            $msg | Out-File $logPath -Append -Encoding UTF8

        }
        catch {

            $msg = "❌ Erreur lors de la création du groupe $($groupe.Name) : $($_.Exception.Message)"

            Write-Host $msg
            $msg | Out-File $logPath -Append -Encoding UTF8
        }

    }
    else {

        $msg = "⚠️ Ligne ignorée : le champ Name est vide."

        Write-Host $msg
        $msg | Out-File $logPath -Append -Encoding UTF8
    }
}

"--- Fin du traitement ---" |
    Out-File $logPath -Append -Encoding UTF8

