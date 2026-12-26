# Einrichtung

Einmalig, etwa eine halbe Stunde. Du brauchst ein Konto, das in Entra Apps registrieren und ihnen zustimmen darf (z. B. Global Administrator), und für den engeren Weg in Schritt 5 zusätzlich Exchange Administrator.

## 1. Rechner vorbereiten

- PowerShell 7.4 oder neuer installieren.
- In PowerShell 7: `Install-Module ExchangeOnlineManagement -MinimumVersion 3.6.0`. Für die geplante Aufgabe mit `-Scope AllUsers`, als Administrator.
- Das Repo in einen Ordner legen, den normale Benutzer nicht ändern können, z. B. `C:\Program Files\GalContactSync`. Die geplante Aufgabe verlangt das.

## 2. App registrieren lassen

Der schnelle Weg, er ersetzt die Schritte 3 und 4:

1. `pwsh -File .\GalContactSync-UI.ps1` als Administrator starten. Dann liegt das Zertifikat im Computerspeicher, wo die geplante Aufgabe es findet.
2. **Connection > Register app**. Das Fenster zeigt einen Code. Auf der genannten Seite eingeben und als Global Administrator anmelden.
3. Das Fenster nennt den Tenant und fragt nach. Erst nach **Yes** wird etwas geändert.
4. Einige Minuten warten, dann „Load people“.

![Register app](bilder/registrieren.png)

Angelegt werden: das Zertifikat (1 Jahr, nicht exportierbar), die App `GalContactSync` mit den Berechtigungen aus Schritt 4 samt Zustimmung und die Rolle `Global Reader`. Ohne den Haken „in all mailboxes“ fehlt das Schreibrecht für Kontakte, dann weiter mit Schritt 5.

Gibt es die App schon, wird sie ergänzt. Gültige Zertifikate anderer Rechner bleiben.

Für die Anmeldung dient die Microsoft-App „Microsoft Graph Command Line Tools“. Sie fragt dabei für dein Konto diese Rechte an: `Application.ReadWrite.All` (App anlegen), `AppRoleAssignment.ReadWrite.All` (ihr die Berechtigungen erteilen), `RoleManagement.ReadWrite.Directory` (ihr die Leserolle geben) und `User.Read`. Sie behält die dabei erteilte Zustimmung für dein Konto, bis du sie in Entra entfernst. Sperrt der Tenant die Anmeldung per Code (Conditional Access), bleibt der Weg von Hand.

## 3. Von Hand: Zertifikat anlegen

Als Administrator. Das Zertifikat ersetzt das Kennwort der App, der private Schlüssel bleibt auf diesem Rechner.

```powershell
$c = New-SelfSignedCertificate -Subject 'CN=GalContactSync' -CertStoreLocation Cert:\LocalMachine\My -KeySpec KeyExchange -KeyExportPolicy NonExportable -NotAfter (Get-Date).AddYears(1)
Export-Certificate -Cert $c -FilePath .\GalContactSync.cer
$c.Thumbprint
```

Nur zum Ausprobieren im eigenen Konto genügt `Cert:\CurrentUser\My`. Die geplante Aufgabe findet es dort nicht.

## 4. Von Hand: App registrieren

Im Entra Admin Center:

1. **App-Registrierungen > Neue Registrierung**, Name `GalContactSync`, nur dieser Tenant, keine Umleitungs-URI.
2. **Zertifikate & Geheimnisse > Zertifikate**: die Datei `GalContactSync.cer` hochladen.
3. **API-Berechtigungen > Microsoft Graph > Anwendungsberechtigungen**: `User.Read.All`, `OrgContact.Read.All`, `GroupMember.Read.All`.
4. **API-Berechtigungen > Von meiner Organisation verwendete APIs > Office 365 Exchange Online > Anwendungsberechtigungen**: `Exchange.ManageAsApp`.
5. **Administratorzustimmung erteilen**.
6. **Rollen und Administratoren**: der App eine Rolle geben, mit der sie Empfänger lesen darf. Laut [Microsoft](https://learn.microsoft.com/powershell/exchange/app-only-auth-powershell-v2) genügt dafür `Global Reader`, im Test-Tenant geprüft.

Notiere Mandanten-ID, Anwendungs-ID (Client) und den Fingerabdruck des Zertifikats.

## 5. Schreibrecht für Kontakte

Zwei Wege, die Abwägung steht in der [README](../README.md#voraussetzungen):

- **Alle Postfächer** (macht „Register app“ mit dem Haken selbst): zusätzlich Microsoft Graph `Contacts.ReadWrite` als Anwendungsberechtigung, dann erneut zustimmen.
- **Nur eine Gruppe:** `Contacts.ReadWrite` in Entra weglassen und die drei Befehle aus der README in Exchange Online PowerShell ausführen. Die Objekt-ID steht unter **Unternehmensanwendungen**, nicht unter App-Registrierungen.

So prüfst du die Begrenzung auf eine Gruppe:

```powershell
Test-ServicePrincipalAuthorization -Identity <ClientId> -Resource postfach@contoso.com
```

`InScope` muss für ein Postfach der Gruppe `True` sein und für ein anderes `False`.

## 6. Verbinden und Gruppen anlegen

`pwsh -File .\GalContactSync-UI.ps1` starten.

1. **Connection:** nach „Register app“ schon ausgefüllt, sonst die notierten Werte eintragen. Dann „Load people“. Erscheinen die Personen, stimmen Anmeldung und Leserechte.

   ![Verbindung](bilder/verbindung.png)

2. **Groups:** Gruppen anlegen. Rechts steht sofort, wer dazugehört.

   ![Gruppen](bilder/gruppen.png)

3. **Who gets what:** Empfänger, Kontakte und Ordner zuweisen.

   ![Zuweisung](bilder/zuweisung.png)

4. **Save**.

Ohne Oberfläche: `GalContactSync.config.example.psd1` nach `GalContactSync.config.psd1` kopieren und anpassen.

## 7. Klein anfangen

1. Eine Empfängergruppe mit einem oder zwei Testpostfächern anlegen.
2. `.\Sync-GalContacts.ps1 -WhatIf` zeigt, was passieren würde.
3. `.\Sync-GalContacts.ps1` schreibt. Danach in Outlook und am Handy nachsehen. Zeigt die App am Handy den Ordner nicht, als Zielordner „Kontakte“ wählen (leerer Pfad).
4. Gleich noch einmal starten: Es darf nichts mehr angelegt oder geändert werden.
5. Erst dann die echte Empfängergruppe eintragen.

Rückweg jederzeit: `.\Sync-GalContacts.ps1 -RemoveProfile <Name>` entfernt alles, was das Profil angelegt hat.

## 8. Täglich laufen lassen

In der Oberfläche unter **Schedule and runs**: Uhrzeit und Konto wählen, **Create schedule**. Das Fenster muss dafür als Administrator laufen. Dieselbe Aufgabe legt `Install-GalSyncTask.ps1` an, siehe [README](../README.md#täglich-laufen-lassen).

![Zeitplan und Läufe](bilder/laeufe.png)

Die Aufgabe läuft mit hohen Rechten. Deshalb dürfen normale Benutzer weder den Ordner des Werkzeugs noch den von PowerShell 7 ändern können, sonst lehnt das Skript ab. Mit beiden unter `C:\Program Files` passt es. Auch das Modul `ExchangeOnlineManagement` muss für alle Benutzer installiert sein (`Install-Module ExchangeOnlineManagement -Scope AllUsers`).

Bei einem gMSA braucht das Konto Leserecht auf den privaten Schlüssel: `certlm.msc` > Zertifikat > Alle Aufgaben > Private Schlüssel verwalten. Dazu Schreibrecht auf den Protokollordner (`LogPath`) samt den Dateien, die dort schon liegen, z. B. `served-mailboxes.json`. Startet die Aufgabe nicht, in der lokalen Sicherheitsrichtlinie nachsehen, ob dem Konto das Anmelden als Stapelverarbeitungsauftrag verweigert ist.

Weiter mit [Betrieb und Fehlersuche](betrieb.md).
