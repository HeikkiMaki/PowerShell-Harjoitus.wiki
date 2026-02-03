# Käyttäjien massaluonti CSV-tiedostosta
 
AD-käyttäjiä on helppo lisätä Excel-tiedostojen perusteella. Henkilötietoja sisältävään Excel-tiedostoon lisätään PowerShell:n vaatimat otsikot. Etunimi on GivenName ja sukunimi on Surname skripteissä, First name ja Last Name graafisessa käyttöliittymässä. Taulukon sarakkeiden järjestyksellä ei ole väliä. Excel-taulukko tallennetaan CSV-muodossa. Suomalaisessa CSV-tiedostossa erotimerkkinä sarakkeiden välissä on puolipiste `;`.

<img width="1352" height="296" alt="image" src="https://github.com/user-attachments/assets/fdd71225-22f7-4ee5-aaea-ff23a44a3d9b" />


# Skripti, jolla luodaan käyttäjätilit CSV-tiedostosta

Käyttäjän lisääminen olemassa olevaan käyttäjäryhmään on helppo toteuttaa käyttjän ns. Pre Windows 2000 -käyttäjätunnuksen (NetBIOS-tunnuksen) perusteella. Tunnukset tallennetaan yhden sarakkeen Excel-taulukkoon. Sarakkeen otsikoksi annetaan vastaava Powershell-termi `SamAccountName`. Taulukko tallennetaan CSV-muodossa.

```powershell
$Password = ConvertTo-SecureString "Q2werty7" -AsPlainText -Force

$UserData = Import-Csv -Path "C:\Users\Administrator\Documents\NewUsers.csv" `
-Delimiter ";" -Encoding Default

$UserData | Out-GridView

$UserData | New-ADUser -AccountPassword $Password -Enabled 1
```

# Käyttäjien lisääminen ryhmään CSV-tiedostosta

<img width="742" height="229" alt="image" src="https://github.com/user-attachments/assets/0f6bc521-66ee-41cd-b909-d7f8a0f46281" />

```powershell
# Luodaan uusi ryhmä projektille

# Kysytään luotavan ryhmän nimi
$RyhmänNimi = Read-Host -Prompt "Mikä on ryhmän nimi?"
Write-Host "Ryhmän nimeksi tulee $RyhmänNimi"

# Kysytään CSV-tiedoston nimi ja polku, josta jäsenet löytyvät
$JäsenTiedosto = Read-Host "Anna tiedoston nimi ja polku, josta jäsenet löytyvät"
Write-Host "Luetaan jäsenten nimet tiedostostosta $JäsenTiedosto"

# Muodostetaan lista CSV-tiedoston perusteella
$JäsenLista = Import-Csv -Path $JäsenTiedosto -Delimiter ";" -Encoding Default

# Luodaan uusi ryhmä
New-ADGroup -Name $RyhmänNimi -DisplayName $RyhmänNimi -GroupScope Global
Write-Host "Luotiin ryhmä nimeltä $RyhmänNimi"

# Luetaan listaa silmukassa ja lisätään jäsen kerraallaan ryhmään
foreach($Jäsen in $JäsenLista)
{
    $Tunnus = $Jäsen.SamAccountName
    Add-ADGroupMember -Identity $RyhmänNimi -Members $Tunnus
    Write-Host "Lisättiin $Tunnus ryhmään $RyhmänNimi"
}
```

# Käyttäjien poistaminen CSV-tiedoston perusteella

<img width="855" height="216" alt="image" src="https://github.com/user-attachments/assets/050601b3-f141-4366-a499-e0df780d1b8d" />

```powershell
# Poistetaan AD:n käyttäjätilejä CSV-tiedoston perusteella

$Polku = Read-Host "Tiedosto, josta poistettavat henkilöt löytyvät on"

$Henkilölista = Import-Csv -Encoding Default -Path $Polku

foreach($Henkilö in $Henkilölista)
{
    $Identity = $Henkilö.SamAccountName
    Remove-ADUser -Identity $Identity -Confirm:0
    Write-Warning "Poistettiin käyttäjä $Identity"
}
```

# Ryhmien ja niiden jäsenten dokumentointi

Ryhmien ja niiden jäsenten dokumentointi vaatii kaksi sisäkkäistä `forEach`-silmukkaa. Ulommassa silmukassa haetaan ryhmät AD:sta ja sisemmässä luetaan kunkin ryhmän jäsenen tiedot. Ryhmän ja jäsenen nimitiedot tallennetaan uuteen objektiin. Objekti lisätään vektoriin. Lopuksi vektori putkitetaan CSV-tiedoston luontikomennolle.



```powershell
# Skripti AD:n ryhmien ja niiden jäsenten dokumentointiin
# =======================================================

# Kysytään käyttäjältä, mihin tiedot tallennetaan

$CsvTiedosto = Read-Host "Anna tiedoston nimi ja polku"

# Tallennetaan ryhmät muuttujaan
$Ryhmät = Get-ADGroup -Filter *

# Luodaan tyhjä vektorimuuttuja, johon tulokset sijoitetaan
$Tulokset = @()

# Otetaan ryhmät yksitellen käsittelyyn silmukassa

forEach($Ryhmä in $Ryhmät)
{
    # Tallennetaan ryhmän jäsenet muuttujaan
    $Jäsenet = Get-ADGroupMember -Identity $Ryhmä.SamAccountName
    Write-Host "Haetaan jäsentiedot ryhmästä $Ryhmä"
    # Luodaan silmukka, jossa käsitellään jäsenet yksitellen
    forEach($Jäsen in $Jäsenet)
    {
        $Tulos = New-Object -TypeName PSObject
        $Tulos | Add-Member -MemberType NoteProperty -Name Ryhmä -Value $Ryhmä.SamAccountName
        $Tulos | Add-Member -MemberType NoteProperty -Name Nimi -Value $Jäsen.name
        $Tulos | Add-Member -MemberType NoteProperty -Name Tunnus -Value $Jäsen.SamAccountName
        $Tulokset = $Tulokset + $Tulos 
    }
}

$Tulokset | Export-Csv -Path $CsvTiedosto -Delimiter ";" -Encoding Unicode
Write-Host "Ryhmät ja niiden jäsenet tallennettu tiedostoon $CsvTiedosto"
```