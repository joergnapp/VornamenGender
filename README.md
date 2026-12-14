# VornamenGender

Bestimmt das Geschlecht eines Vornamens – eine .NET-Klassenbibliothek in VB.NET.

Wer Briefe oder E-Mails automatisch mit „Sehr geehrte Frau …“ oder „Sehr geehrter Herr …“ beginnen will, braucht das Geschlecht zum Vornamen. Wie sich das automatisieren lässt, hat Jörg Michael 2007 in der c't beschrieben ([Heft 17/2007, S. 182](https://www.heise.de/select/ct/archiv/2007/17/seite-182)). Das Problem ist kniffliger, als es aussieht: *Maria* ist weiblich, aber nicht als zweiter Vorname eines Mannes; *Andrea* ist in Deutschland ein Frauen-, in Italien ein Männername; und *Jörk* ist kein Tippfehler, sondern ein echter Name.

Grundlage seiner Software ist eine über Jahre zusammengetragene Datenbank mit über 40 000 Vornamen aus mehr als 50 Ländern und Sprachräumen. Sie enthält nur Namen, die tatsächlich vorkommen; Namen aus vielen Sprachen wurden von Muttersprachlern eingeordnet, bloße Schreibfehler bewusst nicht aufgenommen. Zu jedem Namen ist pro Land die Häufigkeit auf einer einheitlichen, logarithmischen Skala vermerkt. Für die Datenbank hat er eine eigene, flexible Schreibweise entwickelt, die Umlaute, Akzente und Varianten abbildet. Dazu kommt ein Verfahren, das auch Schreibvarianten, Doppelnamen und Abkürzungen auswertet und Namen je nach Land unterschiedlich gewichtet. Das Original in C ist auf dem [c't-Server](https://www.heise.de/ct/ftp/07/17/182/) weiterhin kostenlos erhältlich.

Die Bibliothek ist eine aufgeräumte Portierung von **`gender.c` 1.2** von Jörg Michael, das ursprünglich in [c't 17/2007, S. 182](https://www.heise.de/select/ct/archiv/2007/17/seite-182) veröffentlicht wurde ([Quellcode und Daten](https://www.heise.de/ct/ftp/07/17/182/)). Das Verfahren und die Namensdaten stammen aus dem Original; der Code wurde nach VB.NET übertragen, strukturiert und kommentiert.

```vb
Imports VornamenGender

Dim db As GenderDb = GenderDb.Default
db.GetGender("Anna-Lena")            ' -> Gender.Female
db.GetGender("Andrea", "D")          ' -> mit Land Deutschland
db.CheckNickname("Bill", "William")  ' -> True
```

---

## Inhalt

- [Merkmale](#merkmale)
- [Voraussetzungen](#voraussetzungen)
- [Erstellen](#erstellen)
- [Beispielanwendung](#beispielanwendung)
- [Verwendung](#verwendung)
- [Ergebniswerte](#ergebniswerte)
- [Länder](#länder)
- [Funktionsweise](#funktionsweise)
- [Namensdaten](#namensdaten)
- [Thread-Sicherheit und Leistung](#thread-sicherheit-und-leistung)
- [Lizenz](#lizenz)

---

## Merkmale

- **Rund 47 800 Vornamen** aus **55 Ländern bzw. Regionen**, mit Häufigkeitsangaben je Land.
- **Tolerante Suche**: Groß-/Kleinschreibung, Akzente und Umlaut-Ersatzschreibungen (`ä` = `ae`, `ß` = `ss`, `š` = `s`/`sch`/`sh` …) werden berücksichtigt.
- **Mehrteilige Namen** wie `Anna-Lena`, `Hans Peter` oder `Dr. Karl` werden Wort für Wort ausgewertet und zusammengeführt. Doppelnamen, die als Ganzes im Wörterbuch stehen (`Jean-Claude`), werden zuerst nachgeschlagen.
- **Abkürzungen** wie `Chr.` oder `A.` werden über die Namen ausgewertet, die so beginnen.
- **Länderbezug**: Optional lässt sich ein Land angeben, dessen Namensgebrauch dann stärker zählt (z. B. *Andrea* in Deutschland vs. Italien).
- **Kurz- und Langformen**: `CheckNickname` erkennt rund 750 Paare wie *Bill/William* oder *Achim/Joachim*.
- **Keine externen Dateien nötig**: Die Namensdaten sind gzip-komprimiert in die DLL eingebettet.

## Voraussetzungen

Die Bibliothek wird für **.NET 10** (`net10.0`) erzeugt und kann in Anwendungen ab .NET 10 verwendet werden. Sie hat keine Paketabhängigkeiten; `System.Text.Json` ist Teil von .NET.

Zum Erstellen wird das .NET 10 SDK (oder neuer) benötigt.

## Erstellen

Aufbau des Repositorys:

```
VornamenGender/
├── VornamenGender.slnx                  Projektmappe (Bibliothek + Beispiel)
├── README.md
├── LICENSE                              LGPL 2.1 (Code)
├── LICENSE-DATA                         GFDL 1.2 (Namensdaten)
├── src/
│   └── VornamenGender/                  die Bibliothek
│       ├── VornamenGender.vbproj
│       ├── VornamenGender.vb
│       └── vornamen.json.gz             wird als Ressource in die DLL eingebettet
└── samples/
    └── VornamenGender.Demo/             Beispielanwendung (Konsole)
        ├── VornamenGender.Demo.vbproj
        └── Program.vb
```

Alles bauen:

```bash
dotnet build -c Release
```

NuGet-Paket der Bibliothek erzeugen (das Beispiel wird nicht gepackt):

```bash
dotnet pack -c Release
```

## Beispielanwendung

`samples/VornamenGender.Demo` ist ein kleines Konsolenprogramm, das die Bibliothek per Projektverweis nutzt:

```bash
cd samples/VornamenGender.Demo
dotnet run -- Anna-Lena                 # Anna-Lena: F (weiblich)
dotnet run -- Andrea I                  # mit Land
dotnet run -- --nick Bill William       # Bill = William
dotnet run < namen.txt                  # ein Vorname pro Zeile
```

Rückgabewert: 0 = Ergebnis ausgegeben, 1 = falscher Aufruf, 2 = Fehler (z. B. unbekanntes Land).

## Verwendung

### Datenbank laden

```vb
' Empfohlen: gemeinsame Instanz, wird beim ersten Zugriff einmal geladen
Dim db As GenderDb = GenderDb.Default

' Alternativ: eigene Datendatei oder Stream (gzip-komprimiertes JSON)
Dim db2 As New GenderDb("C:\Daten\vornamen.json.gz")
Dim db3 As New GenderDb(myStream)
```

Das Laden dauert einen Moment. Das Objekt sollte daher wiederverwendet und nicht bei jeder Abfrage neu erzeugt werden.

### Geschlecht bestimmen

```vb
Public Function GetGender(firstName As String,
                          Optional country As String = Nothing,
                          Optional allowCouple As Boolean = False) As Gender
```

| Parameter | Bedeutung |
|---|---|
| `firstName` | Vorname(n), auch mehrteilig oder abgekürzt |
| `country` | optional: Kurzcode (`"D"`) oder englischer Name (`"Germany"`) des bevorzugten Landes. Ein unbekanntes Land löst eine `ArgumentException` aus. |
| `allowCouple` | `True`: Ein weiblicher und ein männlicher Vorname zusammen (`"Anna und Peter"`) ergeben `Gender.Couple` statt `Gender.Error` |

```vb
db.GetGender("Peter")                           ' Male
db.GetGender("Maria")                           ' Female
db.GetGender("Kim")                             ' Unisex (o. ä.)
db.GetGender("Andrea", "I")                     ' Italien: überwiegend männlich
db.GetGender("Andrea", "Germany")               ' Deutschland: weiblich
db.GetGender("Anna Peter", allowCouple:=True)   ' Couple
db.GetGender("Xyzzy")                           ' NotFound
```

> Die Kommentare zeigen das zu erwartende Verhalten; das genaue Ergebnis hängt von den Häufigkeitsangaben in den Namensdaten ab.

### Ergebnis ausgeben

Die Erweiterungsmethoden im Modul `GenderExtensions` liefern das Original-Zeichen bzw. einen deutschen Text:

```vb
Dim g As Gender = db.GetGender("Anna")
Console.WriteLine(g.ToCode())   ' F
Console.WriteLine(g.ToText())   ' weiblich
```

### Kurz- und Langformen vergleichen

```vb
Public Function CheckNickname(name1 As String, name2 As String) As Boolean?
```

Prüft, ob zwei Vornamen dieselbe Person bezeichnen können:

```vb
db.CheckNickname("Bill", "William")   ' True   (Kurz-/Langform, Reihenfolge egal)
db.CheckNickname("C.", "Carl")        ' True   (Abkürzung, nur in dieser Richtung)
db.CheckNickname("Carl", "C.")        ' False
db.CheckNickname("Anna", "Peter")     ' False
```

Rückgabe `Nothing`, wenn einer der Namen länger als 40 Zeichen ist. Mehrteilige Namen (mit Leerzeichen oder Bindestrich) ergeben `False`, sofern sie nicht identisch sind.

## Ergebniswerte

Der Zahlenwert jedes `Gender`-Werts entspricht dem ASCII-Code des Ergebniszeichens im Original, sodass sich alte Auswertungen leicht übertragen lassen.

| `Gender` | Zeichen | Bedeutung |
|---|---|---|
| `Female` | `F` | weiblich |
| `MostlyFemale` | `f` | überwiegend weiblich |
| `Male` | `M` | männlich |
| `MostlyMale` | `m` | überwiegend männlich |
| `Unisex` | `?` | unisex bzw. nicht entscheidbar |
| `Couple` | `C` | Paar (weiblicher und männlicher Vorname, nur mit `allowCouple`) |
| `NotFound` | ` ` | Name nicht im Wörterbuch |
| `Error` | `E` | Widerspruch (weiblich und männlich, Paar nicht erlaubt) |

Ein leerer Name ergibt `Unisex`.

## Länder

Für den Parameter `country` kann der Kurzcode oder der englische Name angegeben werden (Groß-/Kleinschreibung egal).

| Code | Land | Code | Land | Code | Land |
|---|---|---|---|---|---|
| `UK` | Great Britain | `ICE` | Iceland | `MON` | Montenegro |
| `IRE` | Ireland | `DK` | Denmark | `SER` | Serbia |
| `USA` | U.S.A. | `N` | Norway | `SLO` | Slovenia |
| `I` | Italy | `S` | Sweden | `AL` | Albania |
| `M` | Malta | `FIN` | Finland | `GR` | Greece |
| `P` | Portugal | `EST` | Estonia | `RUS` | Russia |
| `E` | Spain | `LTV` | Latvia | `BY` | Belarus |
| `F` | France | `LIT` | Lithuania | `MOL` | Moldova |
| `B` | Belgium | `PL` | Poland | `UKR` | Ukraine |
| `LUX` | Luxembourg | `CZ` | Czech Republic | `ARM` | Armenia |
| `NL` | the Netherlands | `SK` | Slovakia | `AZE` | Azerbaijan |
| `FRI` | East Frisia | `H` | Hungary | `GEO` | Georgia |
| `D` | Germany | `RO` | Romania | `KAZ` | Kazakhstan/Uzbekistan,etc. |
| `A` | Austria | `BG` | Bulgaria | `TR` | Turkey |
| `CH` | Swiss | `BIH` | Bosnia and Herzegovina | `AR` | Arabia/Persia |
| | | `CRO` | Croatia | `ISR` | Israel |
| | | `KOS` | Kosovo | `CHN` | China |
| | | `MK` | Macedonia | `IND` | India/Sri Lanka |
| | | | | `JAP` | Japan |
| | | | | `KOR` | Korea |
| | | | | `VN` | Vietnam |
| | | | | `XX` | other countries |

Die englischen Namen müssen exakt so geschrieben werden wie in der Tabelle (z. B. `"Swiss"`, `"U.S.A."`).

## Funktionsweise

1. **Nachschlagen**: Der Name wird in Suchschlüssel umgewandelt (Großbuchstaben, Akzente entfernt, Umlaute sowohl als `A` als auch als `AE`). Alle passenden Wörterbucheinträge werden gesammelt. Treffer mit genau passender Schreibweise haben Vorrang vor Treffern, die nur über die Ersatzschreibung passen. *Muller* passt also nicht auf *Müller*.
2. **Abstimmen**: Jeder Treffer gibt eine Stimme für seine Geschlechtsklasse ab. Ihr Gewicht ist *Länder-Gewicht × 2^Häufigkeit* im stärksten Land. Länder, in denen der Name deutlich seltener ist als in seinem häufigsten Land, zählen nicht. Das gewählte Land zählt mindestens wie ein Land mit Gewicht 60 und wird zusätzlich achtfach gewertet.
3. **Entscheiden**: Die stärkste und die zweitstärkste Klasse werden verglichen. Bei deutlichem Vorsprung gewinnt die stärkste Klasse (ggf. als „überwiegend“), sonst ist das Ergebnis `Unisex`.
4. **Zusammenführen**: Mehrteilige Namen werden wortweise ausgewertet. Nicht gefundene Teile (z. B. `Dr.`) werden ignoriert. Weiblich + männlich ergibt `Error` bzw. `Couple`.

Besonderheiten:

- Einträge mit Code `1F`/`1M` sind nur als **erster** Vorname eindeutig, an späterer Stelle nur „überwiegend“ (z. B. *Maria* als zweiter Vorname bei Männern).
- Abkürzungen sind nie eindeutig; Abkürzungen bis drei Zeichen (`A.`, `Ch.`) ergeben immer `Unisex`.

## Namensdaten

`vornamen.json.gz` ist eine gzip-komprimierte JSON-Datei mit drei Listen. Dazu kommt das Objekt `about` mit Urheber- und Lizenzhinweis sowie der Änderungshistorie; beim Laden wird es ignoriert.

```json
{
  "about":     { "copyright": "...", "license": "...", "history": [...] },
  "countries": [[30, "UK", "Great Britain", 60], ...],
  "names":     [["Aad", "M", [[40, 4]]], ...],
  "nicknames": [["Abe", "Abraham"], ...]
}
```

| Liste | Aufbau | Anzahl |
|---|---|---|
| `countries` | `[Id, Kurzcode, englischer Name, Gewicht]` – Id = Spaltennummer der Originaldatei, Gewicht ≈ Bevölkerungsgröße | 55 |
| `names` | `[Name, Code, [[Land-Id, Häufigkeit 1–13], …]]` | 47 780 |
| `nicknames` | `[Kurzform, Langform]` | 748 |

Die Häufigkeit ist logarithmisch: 1 = sehr selten, 13 = extrem häufig. Eine Stufe mehr bedeutet ungefähr doppelt so häufig. Stufe 10 entspricht mindestens 2 % der Bevölkerung, Stufe 7 etwa 0,25–0,5 %. Dadurch sind die Werte zwischen den Ländern vergleichbar.

Codes der Namenseinträge:

| Code | Bedeutung | Anzahl |
|---|---|---|
| `M` | männlich | 19 369 |
| `F` | weiblich | 18 454 |
| `?` | unisex | 8 311 |
| `?M` | überwiegend männlich | 911 |
| `?F` | überwiegend weiblich | 718 |
| `1M` | männlich nur als erster Vorname | 8 |
| `1F` | weiblich nur als erster Vorname | 9 |

Namen im Wörterbuch können Akzent-Platzhalter (`<`, `>`, `^`, `´` …) sowie ein `+` enthalten. `+` steht für ein Leerzeichen, einen Bindestrich oder gar nichts.

Eigene Daten im selben Format können über den Konstruktor `New GenderDb(dataFile)` geladen werden.

## Thread-Sicherheit und Leistung

- Nach dem Laden sind alle Daten nur lesbar. Ein `GenderDb`-Objekt, auch `GenderDb.Default`, darf von mehreren Threads gleichzeitig benutzt werden.
- `GenderDb.Default` wird threadsicher und verzögert (`Lazy(Of T)`) beim ersten Zugriff geladen. Das ist die empfohlene Variante für Webdienste und häufige Abfragen.
- Namen über 91 Zeichen werden abgeschnitten.

## Lizenz

Original-Code und Original-Namensdaten: Copyright © 2007–2008 Jörg MICHAEL.

Dieses Projekt ist eine **Bearbeitung** des Originals (Portierung nach VB.NET, Namensdaten nach JSON umgewandelt) und nicht das Original selbst.

| Teil | Lizenz | Lizenztext |
|---|---|---|
| Code (`*.vb`, `*.vbproj`) | GNU Lesser General Public License 2.1 oder neuer (`LGPL-2.1-or-later`) | [LICENSE](LICENSE) |
| Namensdaten (`vornamen.json.gz`) | GNU Free Documentation License 1.2 oder neuer (`GFDL-1.2-or-later`), ohne unveränderliche Abschnitte, ohne Vorder- und Rückseitentexte | [LICENSE-DATA](LICENSE-DATA) |

- Das Original stand unter der *GNU Library General Public License, Version 2 oder neuer*. Diese Bearbeitung nutzt die Option „oder neuer“ und steht unter der LGPL 2.1, dem Nachfolger dieser Lizenz.
- Die Namensdaten stammen aus `nam_dict.txt` 1.2. Alle Namens- und Kurzform-Einträge wurden übernommen und ins JSON-Format umgewandelt. Urheberhinweis, Lizenzhinweis und Änderungshistorie stehen im Objekt `about` der Datei.
- Wer den Code oder die Daten verändert und weitergibt, muss die Änderungen ebenfalls unter der jeweiligen Lizenz veröffentlichen.
- Die DLL enthält die Namensdaten. Wer sie weitergibt, muss deshalb beide Lizenztexte beilegen.

## Originalpublikation

- Artikel: Jörg Michael, „40 000 Namen – Anredebestimmung anhand des Vornamens“, [c't 17/2007, S. 182–183](https://www.heise.de/select/ct/archiv/2007/17/seite-182)
- Quellcode und Namensdaten: [c't-Softlink 07/17/182](https://www.heise.de/ct/ftp/07/17/182/)

Original: `gender.c` 1.2, © Jörg Michael (Version 1.2 von 2008).

### Zitieren

```bibtex
@article{ct2007-17-182,
    author   = {Michael, Jörg},
    title    = {40 000 Namen},
    subtitle = {Anredebestimmung anhand des Vornamens},
    journal  = {c't},
    volume   = {17},
    year     = {2007},
    pages    = {182--183},
    url      = {https://www.heise.de/select/ct/archiv/2007/17/seite-182},
}
```
