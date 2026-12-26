# Betrieb und Fehlersuche

## Läufe ansehen

**Schedule and runs** in der Oberfläche listet die letzten 60 Läufe, neueste zuerst, wahlweise nur die geplanten. Rechts stehen die Postfächer des gewählten Laufs, Probleme oben.

| Anzeige | Bedeutung |
|---|---|
| `OK` | alles in Ordnung |
| `ERRORS` | mindestens ein Postfach mit Fehler |
| `BLOCKED` | Sicherheitsbremse, siehe unten |
| `STOPPED` | Abbruch mit Grund, z. B. Zertifikat nicht gefunden |
| `INTERRUPTED` | ohne Ende abgebrochen, z. B. durch einen Neustart |
| `RUNNING` | arbeitet noch |

Ein Fehler in der Konfigurationsdatei verhindert den Start, dann fehlt der Lauf in der Liste. Der Zeitplan darüber zeigt trotzdem „with errors“.

## Protokoll

Jeder Lauf schreibt eine CSV-Datei `GalContactSync_<Datum>_<Uhrzeit>.csv` in den `LogPath`, eine Zeile je Postfach und Profil:

| Spalte | Bedeutung |
|---|---|
| `Mailbox`, `Profile` | Postfach und Profil |
| `Created`, `Updated`, `Deleted` | angelegte, geänderte und gelöschte Kontakte |
| `Unchanged` | stimmten schon |
| `Photos` | geänderte Fotos |
| `Obsolete` | nicht mehr in den Gruppen, aber nicht gelöscht (`DeleteMissing` aus oder Sicherheitsbremse) |
| `Foreign` | Kontakte im Ordner, die nicht zu diesem Profil gehören, z. B. selbst angelegte. Sie werden nie angefasst |
| `Failed` | einzelne Kontakte mit Fehler |
| `Status` | `OK`, `BLOCKED` (Sicherheitsbremse) oder `ERROR` |
| `Message` | Grund bei `BLOCKED` und `ERROR` |
| `Former` | Postfach ist nicht mehr Empfänger, die Kontakte werden entfernt |
| `Throttled` | wie oft Microsoft gebremst hat |

Wer betroffen ist, steht in `GalContactSync_<Datum>_<Uhrzeit>_changes.csv`: je Kontakt eine Zeile mit Postfach, Profil, `Action` (`Create`, `Update`, `Delete` oder `Blocked` für von der Sicherheitsbremse zurückgehaltene Löschungen), Name und `Detail`. `Detail` nennt bei `Update` das Feld mit altem und neuem Wert, z. B. `department: 'Einkauf' -> 'Vertrieb'`. Die Datei entsteht bei der Vorschau und beim echten Lauf, sobald sich etwas ändert.

Daneben liegt `GalContactSync_<Datum>_<Uhrzeit>.json` mit Art, Beginn, Ende, Rückgabewert und Abbruchgrund. Die Protokolle werden nicht automatisch gelöscht. `served-mailboxes.json` im selben Ordner **nicht löschen**: Ohne diese Datei weiß das Skript nicht mehr, wo es früher Kontakte angelegt hat, und kann dort nicht aufräumen.

## Überwachen

Die geplante Aufgabe zeigt den Rückgabewert als letztes Ergebnis:

| Wert | Bedeutung | Was tun |
|---|---|---|
| 0 | alles in Ordnung | nichts |
| 1 | mindestens ein Postfach mit Fehler, oder Abbruch | Protokoll ansehen. Der nächste Lauf holt Fehlendes nach |
| 2 | Sicherheitsbremse | siehe unten |

## Sicherheitsbremse

Würden auf einmal ungewöhnlich viele Kontakte verschwinden, löscht das Skript nichts und meldet `BLOCKED`. Neue und geänderte Kontakte schreibt es trotzdem.

1. `.\Sync-GalContacts.ps1 -WhatIf` starten und prüfen, wer fehlt. Die Vorschau nennt unter jedem Postfach die Namen: `+` neu, `~` geändert (mit Feld, altem und neuem Wert), `-` wird gelöscht, `!` von der Bremse zurückgehalten. Ab 20 Namen steht der Rest in der Datei `…_changes.csv`.
2. Meist ist eine Regel zu eng oder ein Attribut wurde umbenannt, etwa die Firma. Dann die Gruppe berichtigen.
3. Ist der Rückgang echt, einmal mit `-AllowMassDelete` starten. Das Fenster zeigt den Befehl beim angehaltenen Lauf unter **Schedule and runs**; einen Knopf dafür gibt es mit Absicht nicht.

Ist die Quelle ganz leer, greift die Bremse immer.

Gezählt wird je Postfach und Profil: Löschungen gegen die Kontakte, die das Profil in diesem Ordner schon angelegt hat. Bis `SafetyFreeDeletes` Löschungen gehen immer durch, darüber höchstens der Anteil `1 - SafetyMinRatio`. `-RemoveProfile` entfernt bewusst alles und fragt die Bremse nicht.

Bei kleinen Ordnern greift die Bremse mit den Standardwerten nicht: Bis fünf Löschungen gehen immer durch, von sechs Kontakten können also fünf in einem Lauf verschwinden. Wer das nicht will, setzt `SafetyFreeDeletes = 0`.

Eine zweite Bremse schützt die Empfängerseite. Ist ein Postfach nicht mehr Empfänger eines Profils, entfernt der Lauf dort dessen Kontakte. Träfe das auf einmal ungewöhnlich viele Postfächer, bleibt alles stehen: `BLOCKED former recipients keep their contacts: 2 of 3 mailboxes would lose the contacts`. Gezählt werden hier Postfächer statt Kontakte, mit denselben Grenzen `SafetyFreeDeletes` und `SafetyMinRatio`. Bleibt kein einziger Empfänger übrig, greift sie immer (`no recipients are left`). Auch hier hebt `-AllowMassDelete` die Bremse für einen Lauf auf.

## Zertifikat erneuern

Läuft es ab, scheitert jeder Lauf bei der Anmeldung. Eine Erinnerung einrichten, das Skript warnt nicht vorher.

Am einfachsten **Connection > Register app**, als Administrator: Ist das Zertifikat höchstens noch 30 Tage gültig, legt das Fenster ein neues an und ergänzt es in der App. Danach speichern. Von Hand:

1. Neues Zertifikat anlegen und zusätzlich zum alten in der App hochladen ([Einrichtung](einrichtung.md), Schritte 3 und 4).
2. Neuen Fingerabdruck unter **Connection** eintragen und speichern. Bei einem gMSA das Leserecht auf den Schlüssel vergeben.
3. Einen Lauf abwarten, dann das alte Zertifikat in der App und auf dem Rechner entfernen.

## Häufige Meldungen

| Meldung | Ursache und Abhilfe |
|---|---|
| `Certificate … not found in the computer or user store` | Falscher Fingerabdruck, oder das Zertifikat liegt im Speicher eines anderen Benutzers |
| `Profile '…' is not in …` | Der Name bei `-ProfileName` oder `-RemoveProfile` steht nicht in der Konfiguration; die Meldung zählt die vorhandenen auf |
| `The log folder '…' (LogPath) cannot be created` | Der Ordner aus `LogPath` lässt sich nicht anlegen (Laufwerk fehlt, keine Rechte) |
| `No access to the private key of certificate …` | Das Konto darf den Schlüssel nicht lesen, siehe Einrichtung, Schritt 8 |
| HTTP 403 bei einem Postfach | Kein Schreibrecht. Bei der Begrenzung auf eine Gruppe: Postfach ist kein direktes Mitglied, oder die Änderung ist jünger als 2 Stunden. Zum Ausscheiden eines Postfachs siehe [README](../README.md#voraussetzungen) |
| `… hidden from the address lists, not used as contacts` | So viele Empfänger der Kontaktgruppen sind aus den Adresslisten ausgeblendet und werden deshalb nicht zu Kontakten. Kein Fehler |
| `Another run with this configuration is still active` | Der vorige Lauf arbeitet noch |
| `… does not exist in Exchange Online` | Eine feste Adresse in einer Gruppe gibt es nicht mehr. Aus der Gruppe nehmen |
| `… recipients are not readable in Graph; their contacts stay unchanged` | Exchange kennt die Empfänger, Graph liefert sie nicht. Ihre Kontakte bleiben vorsichtshalber stehen |
| `unknown setting '…'` | Tippfehler in der Konfiguration, die erlaubten Namen stehen dahinter |
| `Sign-in … failed. The application (client) ID is not known in this tenant` | Anwendungs-ID oder Tenant stimmen nicht |
| `Sign-in … failed. The tenant was not found` / `The tenant ID is not valid` | Tenant-Name oder Mandanten-ID prüfen |
| `Sign-in … failed. The certificate is not registered at the app` | Das Zertifikat des Rechners ist in der App nicht hochgeladen |
| `address list '…' not found or empty` | Name der Adressliste prüfen |
| `The list of served mailboxes is damaged` | `served-mailboxes.json` aus einer Sicherung zurückholen |

## Häufige Fragen

**Warum ist ein ausgeschiedener Kollege noch da?** Ein deaktiviertes Konto steht weiter in der GAL. Erst wenn es ausgeblendet oder gelöscht ist oder nicht mehr zur Gruppe gehört, verschwindet der Kontakt beim nächsten Lauf.

**Darf ich einen übernommenen Kontakt ändern?** Nein, der nächste Lauf stellt ihn wieder her. Eigene Notizen gehören in einen eigenen Kontakt.

**Kann ich eigene Kontakte in denselben Ordner legen?** Ja, das Skript fasst sie nie an. Übersichtlicher ist ein eigener Ordner.

**Wie werde ich alles wieder los?** In dieser Reihenfolge, denn ohne App kann das Skript nicht mehr aufräumen:

1. Für jedes Profil `.\Sync-GalContacts.ps1 -RemoveProfile <Name>`. Das Profil muss dafür noch in der Konfiguration stehen.
2. `.\Install-GalSyncTask.ps1 -Remove`.
3. In Entra die App `GalContactSync` löschen (App-Registrierungen). Damit verschwinden ihre Berechtigungen und die Rolle `Global Reader`.
4. Bei der Begrenzung auf eine Gruppe in Exchange Online PowerShell: die Rollenzuweisung, den Verwaltungsbereich und den Dienstprinzipal entfernen, die du mit den drei Befehlen der README angelegt hast.
5. Auf dem Rechner das Zertifikat `CN=GalContactSync` löschen (`certlm.msc`, Eigene Zertifikate), dann den Protokollordner und den Ordner des Werkzeugs.
6. Wer „Register app“ benutzt hat: Unter Unternehmensanwendungen bleibt die Zustimmung für „Microsoft Graph Command Line Tools“; sie lässt sich dort entfernen.
