# Einrichtung

Einmalig, etwa eine halbe Stunde. Du brauchst ein Konto, das in Entra Apps registrieren und ihnen zustimmen darf (z. B. Global Administrator), und für den engeren Weg in Schritt 4 zusätzlich Exchange Administrator.

## 1. Rechner vorbereiten

- PowerShell 7.4 oder neuer installieren.
- In PowerShell 7: `Install-Module ExchangeOnlineManagement -MinimumVersion 3.6.0`. Für die geplante Aufgabe mit `-Scope AllUsers`, als Administrator.
- Das Repo in einen Ordner legen, den normale Benutzer nicht ändern können, z. B. `C:\Program Files\GalContactSync`. Die geplante Aufgabe verlangt das.

## 2. Zertifikat anlegen

Als Administrator. Das Zertifikat ersetzt das Kennwort der App, der private Schlüssel bleibt auf diesem Rechner.

```powershell
$c = New-SelfSignedCertificate -Subject 'CN=GalContactSync' -CertStoreLocation Cert:\LocalMachine\My -KeySpec KeyExchange -KeyExportPolicy NonExportable -NotAfter (Get-Date).AddYears(1)
Export-Certificate -Cert $c -FilePath .\GalContactSync.cer
$c.Thumbprint
```

Nur zum Ausprobieren im eigenen Konto genügt `Cert:\CurrentUser\My`. Die geplante Aufgabe findet es dort nicht.

## 3. App registrieren

Im Entra Admin Center:

1. **App-Registrierungen > Neue Registrierung**, Name `GalContactSync`, nur dieser Tenant, keine Umleitungs-URI.
2. **Zertifikate & Geheimnisse > Zertifikate**: die Datei `GalContactSync.cer` hochladen.
3. **API-Berechtigungen > Microsoft Graph > Anwendungsberechtigungen**: `User.Read.All`, `OrgContact.Read.All`, `GroupMember.Read.All`.
4. **API-Berechtigungen > Von meiner Organisation verwendete APIs > Office 365 Exchange Online > Anwendungsberechtigungen**: `Exchange.ManageAsApp`.
5. **Administratorzustimmung erteilen**.
6. **Rollen und Administratoren**: der App eine Rolle geben, mit der sie Empfänger lesen darf. Laut [Microsoft](https://learn.microsoft.com/powershell/exchange/app-only-auth-powershell-v2) genügt dafür `Global Reader`. Mit dieser Rolle ist das Skript nicht eigens geprüft.

Notiere Mandanten-ID, Anwendungs-ID (Client) und den Fingerabdruck des Zertifikats.

## 4. Schreibrecht für Kontakte

Zwei Wege, die Abwägung steht in der [README](../README.md#voraussetzungen):

- **Alle Postfächer:** zusätzlich Microsoft Graph `Contacts.ReadWrite` als Anwendungsberechtigung, dann erneut zustimmen.
- **Nur eine Gruppe:** `Contacts.ReadWrite` in Entra weglassen und die drei Befehle aus der README in Exchange Online PowerShell ausführen. Die Objekt-ID steht unter **Unternehmensanwendungen**, nicht unter App-Registrierungen.

So prüfst du die Begrenzung auf eine Gruppe:

```powershell
Test-ServicePrincipalAuthorization -Identity <ClientId> -Resource postfach@contoso.com
```

`InScope` muss für ein Postfach der Gruppe `True` sein und für ein anderes `False`.

## 5. Verbinden und Gruppen anlegen

`pwsh -File .\GalContactSync-UI.ps1` starten.

1. **Connection:** die notierten Werte eintragen, dann „Load people“. Erscheinen die Personen, stimmen Anmeldung und Leserechte.

   ![Verbindung](bilder/verbindung.png)

2. **Groups:** Gruppen anlegen. Rechts steht sofort, wer dazugehört.

   ![Gruppen](bilder/gruppen.png)

3. **Who gets what:** Empfänger, Kontakte und Ordner zuweisen.

   ![Zuweisung](bilder/zuweisung.png)

4. **Save**.

Ohne Oberfläche: `GalContactSync.config.example.psd1` nach `GalContactSync.config.psd1` kopieren und anpassen.

## 6. Klein anfangen

1. Eine Empfängergruppe mit einem oder zwei Testpostfächern anlegen.
2. `.\Sync-GalContacts.ps1 -WhatIf` zeigt, was passieren würde.
3. `.\Sync-GalContacts.ps1` schreibt. Danach in Outlook und am Handy nachsehen.
4. Gleich noch einmal starten: Es darf nichts mehr angelegt oder geändert werden.
5. Erst dann die echte Empfängergruppe eintragen.

Rückweg jederzeit: `.\Sync-GalContacts.ps1 -RemoveProfile <Name>` entfernt alles, was das Profil angelegt hat.

## 7. Täglich laufen lassen

`Install-GalSyncTask.ps1`, siehe [README](../README.md#täglich-laufen-lassen). Bei einem gMSA braucht das Konto Leserecht auf den privaten Schlüssel: `certlm.msc` > Zertifikat > Alle Aufgaben > Private Schlüssel verwalten.

Weiter mit [Betrieb und Fehlersuche](betrieb.md).
