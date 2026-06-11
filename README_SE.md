# AD-ExpiringAccounts

PowerShell-skript som skickar individuella e-postaviseringar för Active Directory-konton vars account expiration date närmar sig. Innehåller en hjälpfunktion för krypterade SMTP-credentials och en installer för en Scheduled Task för automatisk återkommande körning.

---

## Filer

| Fil | Beskrivning |
|---|-|
| `Get-ExpiringADAccounts.ps1` | Huvudskript — frågar Active Directory och skickar e-postaviseringar per konto |
| `Save-SmtpCredential.ps1` | Sparar SMTP-credentials i en DPAPI-krypterad fil för autentiserad utskick |
| `Install-ScheduledTask.ps1` | Registrerar eller tar bort en Windows Scheduled Task för huvudskriptet |

---

## Krav

- Windows PowerShell 5.1 eller PowerShell 7+
- [RSAT: Active Directory](https://learn.microsoft.com/en-us/windows-server/remote/remote-server-administration-tools)-modulen installerad, **eller** körning direkt på en domain controller
- Läsbehörighet till Active Directory
- Administratörsbehörighet (krävs endast för Scheduled Task-installern)
- Tillgång till en SMTP-server

---

## Snabbstart

```powershell
# 1. (Valfritt) Spara SMTP-credentials för autentiserat utskick.
#    Kör som samma användare som ska köra huvudskriptet.
.\Save-SmtpCredential.ps1

# 2. Kör aviseringsskriptet.
.\Get-ExpiringADAccounts.ps1 -SmtpServer "smtp.example.com" -Recipient "tickets@example.com"

# 3. (Valfritt) Installera en Scheduled Task för daglig körning (kör som Administrator).
.\Install-ScheduledTask.ps1 -Action Install -SmtpServer "smtp.example.com" -Recipient "tickets@example.com"
```

---

## Save-SmtpCredential.ps1

Frågar efter ett SMTP-användarnamn och lösenord och sparar dem i en DPAPI-krypterad fil (`smtp-credential.xml`) bredvid skriptet. Huvudskriptet läser in filen automatiskt för att autentisera mot SMTP-servern.

- **DPAPI-krypteringen knyter filen till den aktuella användaren *och* maskinen.** Den måste skapas av samma konto (och på samma maskin) som kör `Get-ExpiringADAccounts.ps1`.
- Om huvudskriptet körs under en annan identitet än den som sparade filen misslyckas dekrypteringen och autentiseringen hoppas över.

### Användning

```powershell
# Spara credentials för den interaktiva användaren
.\Save-SmtpCredential.ps1

# Spara credentials för SYSTEM-kontot (så att en SYSTEM-körd Scheduled Task kan använda dem)
psexec -s -i powershell -File "C:\Dev\Powershell\AD-expiring-accounts\Save-SmtpCredential.ps1"
```

> Om ingen credential-fil finns skickar huvudskriptet e-post **utan autentisering** och visar en varning.

---

## Get-ExpiringADAccounts.ps1

### Parametrar

| Parameter | Typ | Standard | Beskrivning |
|---|---|-|-|
| `-DaysUntilExpiration` | int | `30` | Övre gräns: konton som löper ut inom så här många dagar inkluderas |
| `-SmtpServer` | string | *(obligatorisk)* | SMTP-serverns värdnamn eller IP |
| `-SmtpPort` | int | `25` | SMTP-serverns port |
| `-Sender` | string | *(valfri)* | FROM-adress. Om den utelämnas och en credential-fil är inläst används credential-användarnamnet som avsändare |
| `-Recipient` | string | *(obligatorisk)* | TO-adress (ärendehanteringssystem) |
| `-UseSsl` | switch | — | Aktivera SSL för SMTP-anslutningen |
| `-CredentialFilePath` | string | *(auto)* | Sökväg till den DPAPI-krypterade credential-filen. Standard är `smtp-credential.xml` i skriptkatalogen |
| `-StateFilePath` | string | *(auto)* | Sökväg till JSON-state-filen som spårar skickade aviseringar. Standard är `SentNotifications.json` i skriptkatalogen |

### Filtreringslogik

- Endast **aktiverade** konton inkluderas.
- Endast konton med `AccountExpirationDate` **mellan idag och idag + DaysUntilExpiration** inkluderas.
- Konton utan utgångsdatum exkluderas automatiskt.

### E-post per konto

För varje konto som löper ut och ännu inte aviserats skickar skriptet ett e-postmeddelande med:

- **Ämne:** `AD Account Expiring: <UserPrincipalName> (<ExpirationDate>)`
- **Brödtext:** Oformaterad text med konto- och chefsuppgifter
- **Bilagor:** CSV- och XML-filer med en rad för kontot

### Fält i brödtexten

| Fält | Beskrivning |
|---|-|
| Login Name | Användarens inloggningsnamn (`SamAccountName`) |
| First Name | Förnamn |
| Last Name | Efternamn |
| Email | E-postadress |
| Company | Company-attribut |
| Expires | Utgångsdatum (yyyy-MM-dd) |
| Days Left | Dagar till utgång (0 = löper ut idag) |
| Manager — Login Name | Chefens inloggningsnamn |
| Manager — First Name | Chefens förnamn |
| Manager — Last Name | Chefens efternamn |
| Manager — Email | Chefens e-postadress |

Manager-fälten är tomma om ingen chef är tilldelad eller om manager-objektet inte kan slås upp.

### Fält i bilagorna (CSV / XML)

De bifogade exporterna innehåller samma fält som brödtexten plus `UserPrincipalName`: `SamAccountName`, `UserPrincipalName`, `GivenName`, `Surname`, `Mail`, `Company`, `AccountExpirationDate`, `DaysRemaining`, `ManagerSamAccountName`, `ManagerGivenName`, `ManagerSurname`, `ManagerMail`.

### State-spårning

Skriptet underhåller en JSON-state-fil (`SentNotifications.json` som standard) som spårar vilka kombinationer av `SamAccountName` + `AccountExpirationDate` som redan aviserats. Detta förhindrar dubbletter. En unik nyckel bildas av kontonamnet och utgångsdatumet, så samma användare med ett ändrat utgångsdatum får en ny avisering.

### Användning

```powershell
# Skicka med standardvärden (30 dagar, port 25, ingen SSL); avsändare hämtas från sparad credential
.\Get-ExpiringADAccounts.ps1 -SmtpServer "smtp.example.com" -Recipient "tickets@example.com"

# Explicit avsändaradress
.\Get-ExpiringADAccounts.ps1 -SmtpServer "smtp.example.com" -Sender "ad-alerts@example.com" -Recipient "tickets@example.com"

# 60-dagars fönster med SSL på port 587
.\Get-ExpiringADAccounts.ps1 -SmtpServer "smtp.example.com" -SmtpPort 587 -Recipient "tickets@example.com" -UseSsl -DaysUntilExpiration 60

# Egna sökvägar för credential- och state-fil
.\Get-ExpiringADAccounts.ps1 -SmtpServer "smtp.example.com" -Recipient "tickets@example.com" `
    -CredentialFilePath "C:\Secure\smtp-credential.xml" `
    -StateFilePath "C:\State\SentNotifications.json"

# Utförlig utskrift med förloppsinformation
.\Get-ExpiringADAccounts.ps1 -SmtpServer "smtp.example.com" -Recipient "tickets@example.com" -Verbose
```

### Sammanfattning i utskriften

Efter bearbetning skriver skriptet ut en sammanfattning till konsolen:

```
========================================
 Notification Summary
========================================
 Window          : Today to +30 days
 Total found     : 12
 Notified        : 8
 Already sent    : 4
 State file      : C:\Dev\Powershell\AD-expiring-accounts\SentNotifications.json
========================================
```

---

## Install-ScheduledTask.ps1

Registrerar (eller tar bort) en Windows Scheduled Task som kör `Get-ExpiringADAccounts.ps1` enligt ett återkommande schema. Måste köras som Administrator.

> Tasken skickar ingen credential-sökväg; huvudskriptet faller tillbaka på sin standardfil `smtp-credential.xml` bredvid skriptet. Se till att credential-filen sparas av **samma konto som tasken körs som** (se [Save-SmtpCredential.ps1](#save-smtpcredentialps1)).

### Parametrar

| Parameter | Typ | Standard | Beskrivning |
|---|---|-|-|
| `-Action` | string | `Install` | `Install` eller `Uninstall` |
| `-ScriptPath` | string | *(samma mapp)* | Sökväg till `Get-ExpiringADAccounts.ps1`. Standard är samma katalog som installern |
| `-DaysUntilExpiration` | int | `30` | Dagsfönster som skickas till huvudskriptet |
| `-SmtpServer` | string | *(obligatorisk)* | SMTP-serverns värdnamn eller IP |
| `-SmtpPort` | int | `25` | SMTP-serverns port |
| `-Sender` | string | *(valfri)* | Avsändaradress (faller tillbaka på credential-användarnamnet om den utelämnas) |
| `-Recipient` | string | *(obligatorisk)* | Mottagaradress |
| `-UseSsl` | switch | — | Aktivera SSL för SMTP-anslutningen |
| `-TaskName` | string | `AD-ExpiringAccounts` | Namn på Scheduled Task |
| `-TaskDescription` | string | *(auto)* | Beskrivning som visas i Task Scheduler |
| `-RunAsUser` | string | `SYSTEM` | Konto som tasken körs som. Använd `SYSTEM` eller `DOMAIN\ServiceAccount` |
| `-RunAsPassword` | string | | Lösenord för `-RunAsUser` (krävs inte för SYSTEM) |
| `-TriggerTime` | string | `07:00` | Daglig körtid i formatet `HH:mm` |
| `-TriggerDaysInterval` | int | `1` | Kör var N:e dag |

### Användning

```powershell
# Installera med obligatoriska SMTP-parametrar
.\Install-ScheduledTask.ps1 -Action Install -SmtpServer "smtp.example.com" -Recipient "tickets@example.com"

# Installera med SSL, eget schema och service account
.\Install-ScheduledTask.ps1 -Action Install `
    -SmtpServer "smtp.example.com" `
    -SmtpPort 587 `
    -Sender "ad-alerts@example.com" `
    -Recipient "tickets@example.com" `
    -UseSsl `
    -RunAsUser "DOMAIN\svc_reports" `
    -RunAsPassword "P@ssw0rd!" `
    -TriggerTime "06:30" `
    -DaysUntilExpiration 60

# Förhandsgranska utan att göra ändringar
.\Install-ScheduledTask.ps1 -Action Install -SmtpServer "smtp.example.com" -Recipient "tickets@example.com" -WhatIf

# Kör tasken direkt efter installation
Start-ScheduledTask -TaskName "AD-ExpiringAccounts"

# Avinstallera tasken
.\Install-ScheduledTask.ps1 -Action Uninstall

# Avinstallera en task med eget namn
.\Install-ScheduledTask.ps1 -Action Uninstall -TaskName "MyCustomTaskName"
```

### Task-inställningar

Den registrerade tasken konfigureras med:

- **Execution time limit:** 1 timme
- **Multiple instances:** Ignore new (förhindrar överlapp)
- **Start when available:** Ja (kör i kapp om maskinen var avstängd vid triggertillfället)
- **Run only if network available:** Ja
- **Run level:** Highest (förhöjda rättigheter)

---

## Anteckningar

- LDAP-frågan körs direkt mot domain controller med jämförelser på file-time-heltal, så endast matchande konton överförs — ingen fullständig användaruppräkning.
- Exporter använder **UTF-8-kodning**.
- State-filen skapas automatiskt om den inte finns.
- Credential-filen är **per användare och per maskin** (DPAPI); återskapa den om du byter konto eller maskin.
- Få inbyggd hjälp med `Get-Help .\Get-ExpiringADAccounts.ps1 -Full`.
