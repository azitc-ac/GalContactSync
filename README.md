# GalContactSync

Schreibt Einträge der globalen Adressliste (GAL) als Kontakte in Exchange-Online-Postfächer und hält sie aktuell. So stehen die Kolleginnen und Kollegen auch im Handy.

**Stand:** in Entwicklung. Am 23.12.2026 in einem Test-Tenant geprüft: Anlegen, Ändern, Löschen, Sicherheitsbremse, Neustart nach Abbruch, alle drei Arten von Zielordnern, Fotos, 5.000 Kontakte in einem Postfach und die Begrenzung auf die Zielgruppe. Ebenso „Register app“ und ein Lauf mit der so angelegten App. Die geplante Aufgabe lief als SYSTEM auf einem Windows Server 2025. Noch nicht ausprobiert: die geplante Aufgabe mit einem gMSA und viele große Postfächer gleichzeitig.

![Zuweisung im Fenster](docs/bilder/zuweisung.png)

| Dokument | Inhalt |
|---|---|
| Diese Seite | Arbeitsweise, Aufruf und alle Einstellungen |
| [Einrichtung](docs/einrichtung.md) | Schritt für Schritt vom Zertifikat bis zum ersten Lauf |
| [Betrieb und Fehlersuche](docs/betrieb.md) | Protokoll, Sicherheitsbremse, Zertifikat erneuern, Meldungen |

## So arbeitet es

- Personen werden zu **Gruppen** zusammengefasst: fest, nach Regeln wie Company = Contoso, aus vorhandenen Verteilern oder alle.
- Ein **Profil** weist zu: Wer (Gruppen) bekommt welche Kontakte (Gruppen) in welchen Ordner. Der Ordner wird angelegt, wenn er fehlt.
- Ausgeblendete Empfänger werden nie zu Kontakten. Vorschau, Lauf und Fenster nennen ihre Zahl.
- Microsoft Graph liefert die Felder und schreibt die Kontakte.
- Eigene Kontakte erkennt das Skript an versteckten Kennzeichen im Kontakt. Alles andere im Ordner fasst es nie an.
- Die GAL gewinnt: Ändert oder löscht jemand einen übernommenen Kontakt, stellt der nächste Lauf ihn wieder her.
- Wer aus der Quelle verschwindet, verschwindet beim nächsten Lauf auch aus den Postfächern, z. B. nach dem Ausscheiden. Abschaltbar mit `DeleteMissing`.
- Wer nicht mehr Empfänger ist, z. B. nach einem Firmenwechsel, verliert die übernommenen Kontakte. Auch das hängt an `DeleteMissing`.
- Ein geänderter Zielordner zieht um: Die Kontakte verschwinden aus dem alten und entstehen im neuen.
- Gelöschte Kontakte landen nicht in „Gelöschte Elemente“, sie sind sofort weg.
- Sicherheitsbremse: Schrumpft die Quelle auffällig, wird nichts gelöscht. Nach einem echten Personalabbau einmal mit `-AllowMassDelete` starten.

Ein deaktiviertes Konto steht weiter in der GAL, solange es nicht ausgeblendet oder gelöscht ist. Erst dann löscht das Skript den Kontakt.

Welche Ordner ein Handy anzeigt, entscheidet die App dort. Deshalb mit wenigen Postfächern anfangen und am Gerät nachsehen ([Einrichtung](docs/einrichtung.md), Schritt 7). Fehlt der Ordner dort, den Zielordner auf „Kontakte“ stellen; der nächste Lauf zieht die Kontakte um.

## Voraussetzungen

- PowerShell 7.4 oder neuer und das Modul `ExchangeOnlineManagement` ab 3.6.0
- App-Registrierung mit Zertifikat (kein Kennwort). „Register app“ in der Oberfläche legt sie an, von Hand geht es auch ([Einrichtung](docs/einrichtung.md)). In Entra zugestimmt: `User.Read.All`, `OrgContact.Read.All`, `GroupMember.Read.All`, `Exchange.ManageAsApp`, dazu eine Rolle mit Leserecht auf Empfänger
  Wozu: `User.Read.All` und `OrgContact.Read.All` lesen die Felder der Kontakte (Name, Firma, Telefon, Anschrift) für Benutzer und für Mail-Kontakte, `GroupMember.Read.All` die Mitglieder der Verteiler, die in einer Gruppe stehen, `Exchange.ManageAsApp` mit der Leserolle die Empfängerliste samt „aus der Adressliste ausgeblendet“ und Adresslisten. Geschrieben wird mit keinem davon.
- Dazu das Schreibrecht für Kontakte, auf einem von zwei Wegen:

**Einfach: alle Postfächer.** In Entra zusätzlich `Contacts.ReadWrite` zustimmen. Die App darf dann in allen Postfächern Kontakte lesen und schreiben, auch die privaten, aber keine Mails und keine Termine. Weitere Postfachrechte braucht sie nicht.

**Enger: nur eine Gruppe von Postfächern.** `Contacts.ReadWrite` in Entra **nicht** erteilen (es würde die Begrenzung aufheben), sondern in Exchange Online:

```powershell
New-ServicePrincipal -AppId <ClientId> -ObjectId <Objekt-ID der Unternehmensanwendung> -DisplayName GalContactSync
$dn = (Get-Group galsync-targets@contoso.com).DistinguishedName
New-ManagementScope -Name GalSync-Targets -RecipientRestrictionFilter "MemberOfGroup -eq '$dn'"
New-ManagementRoleAssignment -App <ClientId> -Role 'Application Contacts.ReadWrite' -CustomResourceScope GalSync-Targets
```

Es zählen nur direkte Mitglieder der Gruppe. Änderungen wirken nach 30 Minuten bis 2 Stunden. Postfächer, die aus der Gruppe fallen, kann das Skript nicht mehr aufräumen.

Diese Gruppe begrenzt nur das Schreibrecht. Wer Kontakte bekommt, legen weiter die Empfängergruppen der Konfiguration fest. Dient dieselbe Gruppe beidem (`MembersOf`), ist zu beachten:

- `MembersOf` löst verschachtelte Gruppen auf, das Schreibrecht nicht. Mitglieder einer Untergruppe sind dann Empfänger ohne Schreibrecht und stehen in jedem Lauf mit HTTP 403 im Protokoll. Abhilfe: direkt aufnehmen.
- Reihenfolge beim Ausscheiden eines Postfachs: zuerst aus den Empfängern nehmen, einen Lauf abwarten, der die Kontakte entfernt, erst danach aus der Gruppe für das Schreibrecht. Bei einer gemeinsamen Gruppe geht das nicht; dann vorher eine eigene Gruppe für das Schreibrecht anlegen.
- Ist ein Postfach schon ohne Schreibrecht, bleibt es mit HTTP 403 im Protokoll, bis es wieder Mitglied ist und ein Lauf aufräumen konnte, oder bis das Postfach gelöscht ist.

## Oberfläche

```powershell
pwsh -File .\GalContactSync-UI.ps1
```

- **Connection:** „Register app“ legt die App samt Zertifikat und Berechtigungen an und füllt die Felder aus. Die Zertifikatsliste nennt je Zertifikat Antragsteller, Ablaufdatum und Speicher. Dann „Load people“, das liest nur.
- **Groups:** Gruppen anlegen, fest oder nach Regel. Rechts steht sofort, wer gerade dazugehört.
- **Who gets what:** Empfängergruppen, Kontaktgruppen und Ordner wählen. Ein Satz fasst zusammen, wie viele Postfächer wie viele Kontakte bekommen, wie viele ausgeblendete wegfallen und welche Verteiler erst nach erneutem „Load people“ mitzählen.
- **Schedule and runs:** den täglichen Lauf anlegen, ändern oder entfernen und die Ergebnisse aller Läufe ansehen, auch der geplanten. „No previews“ lässt die Vorschauen aus der Liste. „Log folder“ legt fest, wohin die Läufe schreiben (`LogPath`); beim Umstellen nimmt das Fenster die Liste der versorgten Postfächer in den neuen Ordner mit. Hat die Sicherheitsbremse einen Lauf angehalten, steht dort der Befehl, der sie für einen Lauf aufhebt. Für den Zeitplan muss das Fenster als Administrator laufen, „Restart as administrator“ startet es neu.
- **Preview** zeigt je Postfach, was sich ändern würde, auch vor dem Speichern: den Zielordner, die Namen und bei geänderten Kontakten das Feld mit altem und neuem Wert. **Run now** schreibt.

Das Fenster bearbeitet dieselbe Konfigurationsdatei wie das Skript und braucht Windows. Beim Speichern gehen Kommentare in der Datei verloren, die vorige Fassung bleibt als `.bak`. Eine Datei mit einem Schreibfehler oder falschen Wert meldet das Fenster beim Öffnen; lässt sie sich gar nicht lesen, nennt es die Zeile, bleibt leer und speichert nicht, bis die Datei berichtigt oder weggelegt ist. Nicht im Fenster: `Types`, `Fields`, `-AllowMassDelete` und die allgemeinen Einstellungen. Sie bleiben beim Speichern erhalten.

## Aufruf

```powershell
Copy-Item GalContactSync.config.example.psd1 GalContactSync.config.psd1   # dann anpassen
.\Sync-GalContacts.ps1 -WhatIf      # Vorschau, schreibt nichts
.\Sync-GalContacts.ps1
```

| Parameter | Wirkung |
|---|---|
| `-ConfigPath` | andere Konfigurationsdatei |
| `-ProfileName` | nur diese Profile |
| `-Mailbox` | nur diese Postfächer, genannt mit einer ihrer Adressen. Ist eines kein Empfänger des Profils, bricht der Lauf ab |
| `-RemoveProfile` | Kontakte des Profils aus allen versorgten Postfächern entfernen; den Ordner nur, wenn das Skript ihn angelegt hat und er leer ist. Übergeordnete Ordner aus `Path` bleiben |
| `-AllowMassDelete` | Sicherheitsbremse für diesen Lauf aufheben |
| `-WhatIf` | Vorschau je Postfach, mit den Namen der Kontakte, die angelegt, geändert oder gelöscht würden |
| `-Scheduled` | setzt die geplante Aufgabe, damit die Laufliste die Herkunft zeigt |

Rückgabewert: 0 = alles in Ordnung, 1 = Fehler, 2 = Sicherheitsbremse hat Löschungen verhindert.

## Täglich laufen lassen

In der Oberfläche unter **Schedule and runs** oder als Skript:

```powershell
.\Install-GalSyncTask.ps1 -Time 03:30                  # als SYSTEM
.\Install-GalSyncTask.ps1 -Account 'CONTOSO\galsync$'   # als gMSA
.\Install-GalSyncTask.ps1 -Remove
```

Als Administrator starten. Die Aufgabe heißt immer `GalContactSync`: je Rechner eine Konfiguration, `-Remove` entfernt genau diese Aufgabe. Ob sie lief, zeigen **Schedule and runs** oder `Get-ScheduledTaskInfo GalContactSync` (`LastTaskResult`). Das Zertifikat muss im Computerspeicher liegen, und PowerShell 7 muss wie das Werkzeug in einem Ordner liegen, den normale Benutzer nicht ändern können. Sonst bricht die Einrichtung ab. Ein zweiter Lauf mit derselben Konfiguration startet nicht, solange der erste läuft.

## Konfiguration

Unbekannte Einstellungen brechen den Lauf ab.

| Einstellung | Bedeutung |
|---|---|
| `TenantId`, `ClientId`, `CertificateThumbprint`, `Organization` | Anmeldung der App. Das Zertifikat liegt im Speicher des Computers oder des Benutzers |
| `Groups` | Liste der Gruppen, siehe unten |
| `Profiles` | Liste der Zuweisungen, siehe unten |
| `SafetyMinRatio` | Standard 0.9: Fielen mehr als 10 % der Kontakte weg, wird nichts gelöscht |
| `SafetyFreeDeletes` | Standard 5: So viele Löschungen sind immer erlaubt, außer die Quelle ist leer. Bei kleinen Ordnern greift die Bremse damit nicht (von sechs Kontakten können fünf verschwinden); dann `0` setzen |
| `MaxParallelMailboxes` | Standard 8, höchstens 32 |
| `LogPath` | Ordner für die Protokolle (je Lauf eine CSV mit einer Zeile je Postfach und eine JSON mit Beginn, Ende und Ergebnis). Standard `C:\ProgramData\GalContactSync\Logs`. Dort liegt auch `served-mailboxes.json` mit den bisher versorgten Postfächern, nicht löschen |

Je Gruppe. Was zutrifft, wird zusammengezählt. Jede Gruppe lässt sich für Empfänger und für Kontakte verwenden:

| Einstellung | Bedeutung |
|---|---|
| `Name` | eindeutiger Name |
| `Members` | feste Personen, je mit einer ihrer Adressen (der primären oder einer weiteren) |
| `Rules` | Regeln, z. B. `@{ Company = 'Contoso'; Department = 'IT' }`. Innerhalb einer Regel muss alles zutreffen, von mehreren Regeln eine. `*` ist Platzhalter. Felder: Company, Department, Title, Office, City, State, Country, CustomAttribute1 bis CustomAttribute15 |
| `MembersOf` | Mitglieder vorhandener Gruppen, auch verschachtelter. Je Eintrag die primäre Mailadresse einer Gruppe, kein Anzeigename und keine weitere Adresse |
| `AddressLists` | Adresslisten, z. B. `All Contacts` |
| `All` | `$true`: alle |
| `Exclude` | Adressmuster, die nie dazugehören, z. B. `svc-*@contoso.com` |

Je Profil:

| Einstellung | Bedeutung |
|---|---|
| `Name` | eindeutiger Name. Nach dem ersten Lauf nicht mehr ändern, er kennzeichnet die Kontakte |
| `Recipients` | Gruppen, deren Postfächer die Kontakte bekommen |
| `Contacts` | Gruppen, die zu Kontakten werden |
| `Types` | welche Empfängertypen Kontakte werden, Standard `UserMailbox`, `MailUser`, `MailContact` |
| `TargetFolder` | Zielordner aus `Below` und `Path`, siehe unten |
| `Fields` | `Standard` oder eine Liste: givenName, surname, displayName, mail, companyName, department, jobTitle, officeLocation, businessPhone, mobilePhone, street, postalCode, city, state, country |
| `DeleteMissing` | Standard `$true`: Kontakte löschen, die nicht mehr in den Gruppen stehen. `$false`: Sie bleiben und erscheinen im Protokoll als `Obsolete` |
| `Photos` | Standard `$false`. `$true`: Profilfotos der Benutzer mitkopieren (240 x 240). Mail-Kontakte haben keine |
| `Category` | sichtbare Kategorie in Outlook, optional |

Zielordner:

| `Below` | `Path` | Ergebnis |
|---|---|---|
| `Contacts` | leer | direkt im eingebauten Ordner Kontakte |
| `Contacts` | `Firma` | Unterordner von Kontakte |
| `Mailbox` | `Firma` | eigener Kontaktordner neben Kontakte |

`Path` darf mehrere Ebenen haben, z. B. `Firma\Deutschland`.

## Laufzeit

Gemessen mit 5.000 Kontakten in einem Postfach: knapp 10 Minuten beim ersten Mal, 4 Sekunden ohne Änderungen, keine Drosselung. Mehrere Postfächer laufen gleichzeitig (`MaxParallelMailboxes`).

## Prüfen

`tools\vorab_pruefen.ps1` prüft den Commit. `tools\einrichten.ps1` richtet einmal je Klon die Push-Sperre ein, dann lässt `git push` nur geprüfte Commits durch.

## Lizenz

[MIT](LICENSE)
