# Outlook winmail.dat Fix

Kleines Windows-Programm, das im klassischen Outlook (Microsoft 365, Outlook 2016 bis 2024) abschaltet,
dass Mails im Outlook-eigenen Format TNEF verschickt werden. Empfänger erhalten dann wieder normale
Anhänge statt einer Datei `winmail.dat`.

**Download und Anleitung:** https://suetti.github.io/outlook-winmail-fix/

## Was das Programm macht

- Setzt genau einen Wert in der Registry des angemeldeten Windows-Benutzers:
  `HKCU\Software\Microsoft\Office\16.0\Outlook\Preferences`, `DisableTNEF` = `1` (DWORD).
- Startet Outlook auf Knopfdruck neu, damit die Einstellung wirkt. Outlook wird dabei nur gebeten,
  sich zu schließen (wie ein Klick auf das ✕); offene Mails fragen wie gewohnt nach.
- „Einstellung wieder entfernen“ löscht ausschließlich diesen Wert.

Es löscht keine Dateien, ändert keine Profile, Postfächer oder Kontakte, braucht keine
Administratorrechte und baut keine Netzwerkverbindung auf.

## Ohne Programm

Dieselbe Einstellung lässt sich auch direkt setzen, danach Outlook neu starten:

```
reg add HKCU\Software\Microsoft\Office\16.0\Outlook\Preferences /v DisableTNEF /t REG_DWORD /d 1 /f
```

## Hinweise

- Die EXE ist digital signiert (Authenticode über Azure Artifact Signing, mit Zeitstempel). Weil das
  Programm neu ist, können Windows SmartScreen und Browser anfangs trotzdem warnen. Jede Release-Datei
  wird von GitHub Actions aus diesem Quellcode gebaut und dort signiert; die SHA-256-Prüfsumme steht im
  jeweiligen Release.
- Voraussetzung: Windows 10 oder 11 mit .NET Framework 4.8 (bei Windows 10/11 vorhanden).
- Das neue Outlook für Windows wird nicht unterstützt.

## Bauen

```
dotnet build src/WinmailFix/WinmailFix.csproj -c Release
```

Ergebnis: `src/WinmailFix/bin/Release/net48/Outlook-winmail-Fix.exe`. Ein Tag `v*` erzeugt über
GitHub Actions ein Release mit signierter EXE und Prüfsumme.

## English

Small Windows tool that sets `DisableTNEF=1` for classic Outlook (Microsoft 365, 2016–2024) so recipients
get normal attachments instead of `winmail.dat`. It writes only that one per-user registry value,
needs no admin rights and can remove the value again. Built from this source and Authenticode-signed by GitHub Actions.

## Lizenz und Haftung

MIT-Lizenz, siehe [LICENSE](LICENSE). Bereitgestellt ohne Gewähr. Herausgeber: [sütti.it](https://suetti.it)
· [Impressum](https://suetti.it/impressum) · [Datenschutz](https://suetti.it/datenschutz)
