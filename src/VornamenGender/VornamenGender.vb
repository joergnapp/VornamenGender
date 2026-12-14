' =====================================================================================================
'  VornamenGender.vb – Geschlecht eines Vornamens bestimmen (Klassenbibliothek, net10.0)
'
'  Original: "gender.c" 1.2 (2008-11-30), c't 17/2007, S. 182
'  Copyright (c) 2007-2008 Jörg MICHAEL
'
'  GEÄNDERT: 2026 – Portierung nach VB.NET, Umbau zur .NET-Klassenbibliothek, Namensdaten als JSON eingebettet.
'  Dies ist eine Bearbeitung des Originals, nicht das Original.
'
'  This library is free software; you can redistribute it and/or modify it under the terms of the
'  GNU Lesser General Public License as published by the Free Software Foundation; either version 2.1
'  of the License, or (at your option) any later version.  (Das Original stand unter der GNU Library
'  General Public License, Version 2 oder neuer; diese Bearbeitung nutzt die Option "oder neuer".)
'  This library is distributed in the hope that it will be useful, but WITHOUT ANY WARRANTY; without
'  even the implied warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the file
'  LICENSE for details.
'
'  Namensdaten (vornamen.json.gz): GNU Free Documentation License 1.2 oder neuer, siehe LICENSE-DATA.
'
'  Verwendung:
'      Imports VornamenGender
'      Dim db As GenderDb = GenderDb.Default          ' Namensdaten sind in der DLL eingebettet
'      db.GetGender("Anna-Lena")                      ' -> Gender.Female
'      db.GetGender("Andrea", "D")                    ' mit Land (Kurzcode oder englischer Name)
'      db.CheckNickname("Bill", "William")            ' -> True
'
'  Thread-Sicherheit: Nach dem Laden sind alle Daten nur lesbar; ein GenderDb-Objekt (auch GenderDb.Default)
'  darf von mehreren Threads gleichzeitig benutzt werden.
'
'  Funktionsweise in Kürze:
'    1. Name tolerant nachschlagen (Groß/Klein, Umlaute, Trennzeichen) -> Liste von Wörterbuch-Einträgen.
'    2. Jeder Eintrag "stimmt" mit Gewicht (Länder-Gewicht * 2^Häufigkeit) für seine Geschlechtsklasse.
'    3. Stärkste und zweitstärkste Klasse vergleichen: deutlicher Vorsprung -> eindeutig bzw. "überwiegend",
'       sonst unisex.
'    4. Mehrteilige Namen ("Hans Peter") wort-weise auswerten und zusammenführen.
' =====================================================================================================
Option Strict On
Option Infer On

Imports System.Globalization
Imports System.IO
Imports System.IO.Compression
Imports System.Text
Imports System.Text.Json
Imports System.Text.RegularExpressions
Imports System.Threading


    ''' <summary>Ergebnis der Geschlechtsbestimmung. Der Zahlenwert ist der ASCII-Code des Original-Zeichens.</summary>
    Public Enum Gender
        Female = 70         ' F  weiblich
        MostlyFemale = 102  ' f  überwiegend weiblich
        Male = 77           ' M  männlich
        MostlyMale = 109    ' m  überwiegend männlich
        Unisex = 63         ' ?  unisex / nicht entscheidbar
        Couple = 67         ' C  Paar (weiblicher und männlicher Vorname)
        NotFound = 32       '    Name nicht im Wörterbuch
        [Error] = 69        ' E  Widerspruch (weiblich und männlich, Paar nicht erlaubt)
    End Enum

    Public Module GenderExtensions
        ''' <summary>Original-Zeichen: F f M m ? C (Leerzeichen) E</summary>
        <Runtime.CompilerServices.Extension>
        Public Function ToCode(g As Gender) As Char
            Return ChrW(CInt(g))
        End Function

        <Runtime.CompilerServices.Extension>
        Public Function ToText(g As Gender) As String
            Select Case g
                Case Gender.Female : Return "weiblich"
                Case Gender.MostlyFemale : Return "überwiegend weiblich"
                Case Gender.Male : Return "männlich"
                Case Gender.MostlyMale : Return "überwiegend männlich"
                Case Gender.Unisex : Return "unisex"
                Case Gender.Couple : Return "Paar"
                Case Gender.NotFound : Return "nicht gefunden"
                Case Else : Return "Fehler"
            End Select
        End Function
    End Module

    ' =================================================================================================
    '  Normalisierung: Namen -> Suchschlüssel
    ' =================================================================================================
    Friend NotInheritable Class NameNormalizer

        ''' <summary>Zeichen, die beim Vergleich ignoriert werden (Akzent-Platzhalter in den Wörterbuch-Tokens).</summary>
        Private Const IgnoredChars As String = "<>^,´'`~°/"

        ' Umlaute und Sonderbuchstaben: Grundbuchstabe (komprimiert) und Zusatzbuchstabe (expandiert),
        ' z. B. ä -> A bzw. AE, ß -> S bzw. SS, ñ -> N bzw. NH.
        Private Const LowerChars As String = "àáâãåäæçðèéêëìíîïñòóôõöøœšßþùúûüýÿ"
        Private Const UpperChars As String = "ÀÁÂÃÅÄÆÇÐÈÉÊËÌÍÎÏÑÒÓÔÕÖØŒŠßÞÙÚÛÜÝŸ"
        Private Const BaseLetters As String = "AAAAAAACDEEEEIIIINOOOOOOOSSTUUUUYY"
        Private Const ExtraLetters As String = "    AEE          H    EEE SH   E  "

        Private Shared ReadOnly BaseLetter As New Dictionary(Of Char, Char)
        Private Shared ReadOnly ExtraLetter As New Dictionary(Of Char, Char)
        ' Buchstaben, die im Wörterbuch auf mehrere Arten geschrieben werden (S/SCH/SH usw.)
        Private Shared ReadOnly Alternatives As New Dictionary(Of Char, String())

        Shared Sub New()
            For i As Integer = 0 To LowerChars.Length - 1
                For Each c As Char In {LowerChars(i), UpperChars(i)}
                    BaseLetter(c) = BaseLetters(i)
                    If ExtraLetters(i) <> " "c Then ExtraLetter(c) = ExtraLetters(i)
                Next
            Next
            Dim sch As String() = {"S", "SCH", "SH"}
            Dim cz As String() = {"C", "CH"}
            Dim dj As String() = {"D", "DJ"}
            Alternatives("Š"c) = sch : Alternatives("š"c) = sch
            Alternatives("Č"c) = cz : Alternatives("č"c) = cz
            Alternatives("Đ"c) = dj : Alternatives("đ"c) = dj
        End Sub

        ''' <summary>Alle Schreibweisen eines Namens als Großbuchstaben-Schlüssel (komprimiert oder expandiert).</summary>
        Private Shared Function KeyVariants(name As String, expandUmlauts As Boolean) As HashSet(Of String)
            Dim variants As New List(Of String) From {""}
            For Each ch As Char In name
                If IgnoredChars.IndexOf(ch) >= 0 Then Continue For
                Dim options As String()
                If ch = "-"c Then
                    options = {" "}                         ' Bindestrich = Leerzeichen
                ElseIf ch = "+"c Then
                    options = {" ", ""}                     ' '+' im Wörterbuch: Leerzeichen/Bindestrich oder nichts
                ElseIf ch = "ß"c OrElse ch = "ẞ"c Then
                    options = {If(expandUmlauts, "SS", "S")}
                ElseIf Alternatives.ContainsKey(ch) Then
                    options = Alternatives(ch)
                ElseIf BaseLetter.ContainsKey(ch) Then
                    Dim t As String = BaseLetter(ch).ToString()
                    If expandUmlauts AndAlso ExtraLetter.ContainsKey(ch) Then t &= ExtraLetter(ch).ToString()
                    options = {t}
                ElseIf AscW(ch) < 128 Then
                    options = {Char.ToUpperInvariant(ch).ToString()}
                Else
                    ' sonstige Akzentbuchstaben (č, ž ...): Akzent entfernen
                    Dim sb As New StringBuilder()
                    For Each c As Char In ch.ToString().Normalize(NormalizationForm.FormKD)
                        If CharUnicodeInfo.GetUnicodeCategory(c) <> UnicodeCategory.NonSpacingMark Then sb.Append(c)
                    Next
                    options = {sb.ToString().ToUpperInvariant()}
                End If

                Dim extended As New List(Of String)(variants.Count * options.Length)
                For Each prefix As String In variants
                    For Each o As String In options
                        extended.Add(prefix & o)
                    Next
                Next
                variants = extended
            Next

            Dim result As New HashSet(Of String)
            For Each v As String In variants
                result.Add(Regex.Replace(v, " +", " ").Trim(" "c))
            Next
            Return result
        End Function

        ''' <summary>Alle Suchschlüssel eines Namens (komprimierte und expandierte Umlaute).</summary>
        Public Shared Function AllKeys(name As String) As HashSet(Of String)
            Dim keys As HashSet(Of String) = KeyVariants(name, False)
            keys.UnionWith(KeyVariants(name, True))
            Return keys
        End Function

        ''' <summary>Nur die Schlüssel mit expandierten Umlauten (ä = ae).</summary>
        Public Shared Function ExpandedKeys(name As String) As HashSet(Of String)
            Return KeyVariants(name, True)
        End Function

        ''' <summary>
        ''' Vergleichsform für "Schreibweise passt genau": Groß/Klein und Akzente ohne Ersatzschreibung
        ''' (é, á, ç ...) spielen keine Rolle, Umlaute (ä, ö, ü, å, ø, ñ, ß ...) schon.
        ''' </summary>
        Public Shared Function SimilarityForm(s As String) As String
            Dim sb As New StringBuilder()
            For Each original As Char In s
                If IgnoredChars.IndexOf(original) >= 0 Then Continue For
                Dim c As Char = If(original = "-"c, " "c, original)
                If BaseLetter.ContainsKey(c) AndAlso Not ExtraLetter.ContainsKey(c) Then
                    sb.Append(Char.ToLowerInvariant(BaseLetter(c)))
                Else
                    sb.Append(c)
                End If
            Next
            Return Regex.Replace(sb.ToString(), " +", " ").Trim(" "c).ToLowerInvariant()
        End Function

        ''' <summary>Wörterbuchnamen können ein '+' enthalten (= Bindestrich/Leerzeichen oder nichts).</summary>
        Public Shared Function SimilarityForms(rawName As String) As HashSet(Of String)
            Return New HashSet(Of String) From {
                SimilarityForm(rawName.Replace("+", " ")),
                SimilarityForm(rawName.Replace("+", ""))}
        End Function

    End Class

    ' =================================================================================================
    '  Die Namensdatenbank
    ' =================================================================================================
    Public NotInheritable Class GenderDb

        ' ---- Feste Parameter des Verfahrens (im Original unbenannte Zahlen) --------------------------

        ''' <summary>Längere Vornamen werden als Fehler bzw. nicht äquivalent behandelt.</summary>
        Private Const MaxNameLength As Integer = 40

        ''' <summary>Das gewählte Land zählt mindestens wie ein Land mit diesem Gewicht ...</summary>
        Private Const SelectedCountryMinWeight As Integer = 60
        ''' <summary>... und wird zusätzlich so oft stärker gewertet.</summary>
        Private Const SelectedCountryFactor As Integer = 8

        ''' <summary>Länder, in denen ein Name um mehr Stufen seltener ist als in seinem häufigsten Land, zählen nicht.</summary>
        Private Const MaxFrequencyGap As Integer = 3

        ''' <summary>Abkürzungen bis zu dieser Länge ("A.", "Ch.") ergeben immer unisex.</summary>
        Private Const MaxUnisexAbbreviationLength As Integer = 3

        ' Geschlechtsklassen als Bit-Flags (wer wurde unter den Treffern gesehen?)
        Private Const FemaleBit As Integer = 1
        Private Const MostlyFemaleBit As Integer = 2
        Private Const MaleBit As Integer = 4
        Private Const MostlyMaleBit As Integer = 8
        Private Const UnisexBit As Integer = 16
        Private Const NotFoundBit As Integer = 32
        Private Const OtherBit As Integer = 64

        ''' <summary>
        ''' Hat die stärkste Geschlechtsklasse mit gewähltem Land einen so großen Vorsprung, werden alle
        ''' anderen Klassen ignoriert?   gap = Häufigkeitsabstand, ratioLog = Zweierlogarithmus des Stimmenverhältnisses.
        ''' </summary>
        Private Shared Function IsOverwhelming(gap As Integer, ratioLog As Integer) As Boolean
            Return gap * 2 + ratioLog >= 10 OrElse (gap >= -1 AndAlso ratioLog >= 7) OrElse (gap >= 0 AndAlso ratioLog >= 4)
        End Function

        ''' <summary>Deutlicher Vorsprung: "eindeutig" wird zu "überwiegend" (F -> f, M -> m).</summary>
        Private Shared Function IsDominant(gap As Integer, ratioLog As Integer) As Boolean
            Return gap * 2 + ratioLog >= 6 OrElse (gap >= -1 AndAlso ratioLog >= 4) OrElse (gap >= 0 AndAlso ratioLog >= 2)
        End Function

        ' ---- Datenstrukturen ---------------------------------------------------------------------------

        Private Structure CountryInfo
            Public Id As Integer          ' Spaltennummer in der Originaldatei (30..84)
            Public Code As String         ' Kurzcode, z. B. "D"
            Public Name As String         ' englischer Name, z. B. "Germany"
            Public Weight As Integer      ' Gewicht (Bevölkerungsgröße, grob), mindestens 1
        End Structure

        ''' <summary>Ein Eintrag der Namensliste.</summary>
        Private NotInheritable Class NameEntry
            Public Seq As Integer                           ' Reihenfolge in der Quelldatei
            Public Raw As String                            ' Name wie im Wörterbuch (mit <..>-Tokens und '+')
            Public Code As String                           ' M, F, ?, ?M, ?F, 1M, 1F
            Public Frequency As Dictionary(Of Integer, Integer)   ' Land -> Häufigkeit 1..13
            Public SimilarForms As HashSet(Of String)
            Public ExpandedKeys As HashSet(Of String)
        End Class

        Private ReadOnly _countries As New List(Of CountryInfo)
        Private ReadOnly _weightByCountry As New Dictionary(Of Integer, Integer)
        ' Suchschlüssel -> Einträge (in Quelldatei-Reihenfolge)
        Private ReadOnly _entriesByKey As New Dictionary(Of String, List(Of NameEntry))
        Private _sortedKeys As List(Of String)                       ' für Präfixsuche (Abkürzungen)
        Private ReadOnly _nicknamePairs As New HashSet(Of String)   ' "kurzSchlüssel<TAB>langSchlüssel"

        ' ---- Laden --------------------------------------------------------------------------------------

        ''' <summary>Name der in die DLL eingebetteten Namensdaten (gzip-komprimiertes JSON).</summary>
        Private Const ResourceName As String = "vornamen.json.gz"

        Private Shared ReadOnly _default As New Lazy(Of GenderDb)(
            Function() New GenderDb(), LazyThreadSafetyMode.ExecutionAndPublication)

        ''' <summary>
        ''' Gemeinsame Instanz (wird beim ersten Zugriff geladen, danach wiederverwendet).
        ''' Empfohlen für Webdienste und alle Fälle, in denen oft nachgeschlagen wird.
        ''' </summary>
        Public Shared ReadOnly Property [Default] As GenderDb
            Get
                Return _default.Value
            End Get
        End Property

        ''' <summary>Lädt die in die DLL eingebetteten Namensdaten. Das Laden dauert einen Moment – Objekt wiederverwenden.</summary>
        Public Sub New()
            Using stream As Stream = GetType(GenderDb).Assembly.GetManifestResourceStream(ResourceName)
                If stream Is Nothing Then Throw New InvalidOperationException("Eingebettete Namensdaten nicht gefunden: " & ResourceName)
                Load(stream)
            End Using
        End Sub

        ''' <summary>Lädt die Namensdaten aus einer eigenen Datei (vornamen.json.gz).</summary>
        Public Sub New(dataFile As String)
            Using stream As FileStream = File.OpenRead(dataFile)
                Load(stream)
            End Using
        End Sub

        ''' <summary>Lädt die Namensdaten aus einem Stream (gzip-komprimiertes JSON).</summary>
        Public Sub New(gzipStream As Stream)
            Load(gzipStream)
        End Sub

        Private Sub Load(gzipStream As Stream)
            Using gz As New GZipStream(gzipStream, CompressionMode.Decompress)
                Using doc As JsonDocument = JsonDocument.Parse(gz)
                    LoadCountries(doc.RootElement.GetProperty("countries"))
                    LoadNames(doc.RootElement.GetProperty("names"))
                    LoadNicknames(doc.RootElement.GetProperty("nicknames"))
                End Using
            End Using
            _sortedKeys = New List(Of String)(_entriesByKey.Keys)
            _sortedKeys.Sort(StringComparer.Ordinal)
        End Sub

        Private Sub LoadCountries(json As JsonElement)
            For Each c As JsonElement In json.EnumerateArray()
                Dim info As New CountryInfo With {
                    .Id = c(0).GetInt32(), .Code = c(1).GetString(), .Name = c(2).GetString(),
                    .Weight = Math.Max(c(3).GetInt32(), 1)}
                _countries.Add(info)
                _weightByCountry(info.Id) = info.Weight
            Next
        End Sub

        Private Sub LoadNames(json As JsonElement)
            Dim seq As Integer = 0
            For Each n As JsonElement In json.EnumerateArray()
                Dim raw As String = n(0).GetString()
                Dim entry As New NameEntry With {
                    .Seq = seq, .Raw = raw, .Code = n(1).GetString(),
                    .Frequency = New Dictionary(Of Integer, Integer),
                    .SimilarForms = NameNormalizer.SimilarityForms(raw),
                    .ExpandedKeys = NameNormalizer.ExpandedKeys(raw.Replace("+", "-"))}
                For Each f As JsonElement In n(2).EnumerateArray()
                    entry.Frequency(f(0).GetInt32()) = f(1).GetInt32()
                Next
                For Each key As String In NameNormalizer.AllKeys(raw)
                    Dim list As List(Of NameEntry) = Nothing
                    If Not _entriesByKey.TryGetValue(key, list) Then
                        list = New List(Of NameEntry)
                        _entriesByKey(key) = list
                    End If
                    list.Add(entry)
                Next
                seq += 1
            Next
        End Sub

        Private Sub LoadNicknames(json As JsonElement)
            For Each pair As JsonElement In json.EnumerateArray()
                For Each ks As String In NameNormalizer.AllKeys(pair(0).GetString())
                    For Each kl As String In NameNormalizer.AllKeys(pair(1).GetString())
                        _nicknamePairs.Add(ks & vbTab & kl)
                    Next
                Next
            Next
        End Sub

        ''' <summary>Land-ID zu Kurzcode ("D") oder englischem Namen ("Germany"); -1 = kein Land angegeben.</summary>
        Private Function FindCountryId(country As String) As Integer
            If String.IsNullOrEmpty(country) Then Return -1
            For Each c As CountryInfo In _countries
                If String.Equals(c.Code, country, StringComparison.OrdinalIgnoreCase) OrElse
                   String.Equals(c.Name, country, StringComparison.OrdinalIgnoreCase) Then Return c.Id
            Next
            Throw New ArgumentException("Unbekanntes Land: " & country, NameOf(country))
        End Function

        ' =============================================================================================
        '  Einen einzelnen Namen auswerten
        ' =============================================================================================

        ''' <summary>Alle Wörterbuch-Einträge, die zum Suchwort passen könnten (in Quelldatei-Reihenfolge).</summary>
        Private Function FindCandidates(word As String, isAbbreviation As Boolean) As List(Of NameEntry)
            Dim result As New List(Of NameEntry)

            If Not isAbbreviation Then
                Dim bySeq As New Dictionary(Of Integer, NameEntry)
                For Each key As String In NameNormalizer.AllKeys(word)
                    Dim list As List(Of NameEntry) = Nothing
                    If _entriesByKey.TryGetValue(key, list) Then
                        For Each e As NameEntry In list
                            bySeq(e.Seq) = e
                        Next
                    End If
                Next
                result.AddRange(bySeq.Values)
            Else
                ' Abkürzung "Chr.": alle Namen, die mit den Buchstaben davor beginnen und länger sind
                Dim byIdentity As New Dictionary(Of String, NameEntry)
                For Each prefix As String In NameNormalizer.AllKeys(word.Substring(0, word.Length - 1))
                    Dim i As Integer = _sortedKeys.BinarySearch(prefix, StringComparer.Ordinal)
                    If i < 0 Then i = Not i
                    While i < _sortedKeys.Count AndAlso _sortedKeys(i).StartsWith(prefix, StringComparison.Ordinal)
                        If _sortedKeys(i).Length > prefix.Length Then
                            For Each e As NameEntry In _entriesByKey(_sortedKeys(i))
                                Dim identity As String = e.Code & "|" & e.Raw
                                If Not byIdentity.ContainsKey(identity) Then byIdentity(identity) = e
                            Next
                        End If
                        i += 1
                    End While
                Next
                result.AddRange(byIdentity.Values)
            End If

            result.Sort(Function(a As NameEntry, b As NameEntry) a.Seq.CompareTo(b.Seq))
            Return result
        End Function

        ''' <summary>Geschlechtsklasse eines Wörterbucheintrags. "1F"/"1M" gelten nur beim ersten Vornamen voll.</summary>
        Private Shared Function ClassOf(code As String, isFirstName As Boolean) As Gender
            If isFirstName Then
                If code = "1F" Then Return Gender.Female
                If code = "1M" Then Return Gender.Male
            End If
            Select Case code
                Case "F" : Return Gender.Female
                Case "1F", "?F" : Return Gender.MostlyFemale
                Case "M" : Return Gender.Male
                Case "1M", "?M" : Return Gender.MostlyMale
                Case "?" : Return Gender.Unisex
                Case Else : Return Gender.NotFound
            End Select
        End Function

        ''' <summary>Index 0..6 der Geschlechtsklasse für die Stimmen-Tabelle.</summary>
        Private Shared Function ClassBit(g As Gender) As Integer
            Select Case g
                Case Gender.Female : Return FemaleBit
                Case Gender.MostlyFemale : Return MostlyFemaleBit
                Case Gender.Male : Return MaleBit
                Case Gender.MostlyMale : Return MostlyMaleBit
                Case Gender.Unisex : Return UnisexBit
                Case Else : Return OtherBit
            End Select
        End Function

        Private Shared Function ClassIndex(bit As Integer) As Integer
            Select Case bit
                Case FemaleBit : Return 0
                Case MostlyFemaleBit : Return 1
                Case MaleBit : Return 2
                Case MostlyMaleBit : Return 3
                Case UnisexBit : Return 4
                Case Else : Return 6
            End Select
        End Function

        ''' <summary>
        ''' Stimmenstärke eines Eintrags: das beste Land bestimmt sie.
        ''' Stimmen = Länder-Gewicht * 2^Häufigkeit (gewähltes Land: stärker gewichtet).
        ''' </summary>
        Private Function CountVotes(entry As NameEntry, selectedCountryId As Integer) As (Votes As Long, Frequency As Integer)
            ' Länder, in denen der Name deutlich seltener ist als in seinem häufigsten Land, zählen nicht
            Dim topFrequency As Integer = 0
            For Each f As Integer In entry.Frequency.Values
                If f > topFrequency Then topFrequency = f
            Next
            Dim minFrequency As Integer = (topFrequency + 1) \ 2
            If minFrequency <= 1 Then minFrequency = topFrequency
            If minFrequency < topFrequency - MaxFrequencyGap Then minFrequency = topFrequency - MaxFrequencyGap

            Dim bestVotes As Long = 1
            Dim bestFrequency As Integer = 0
            Dim found As Boolean = False
            For Each ci As CountryInfo In _countries
                Dim frequency As Integer
                If Not entry.Frequency.TryGetValue(ci.Id, frequency) Then Continue For
                If frequency < minFrequency Then Continue For

                Dim votes As Long = ci.Weight
                If ci.Id = selectedCountryId Then
                    votes = Math.Max(votes, CLng(SelectedCountryMinWeight)) * SelectedCountryFactor
                End If
                If frequency > 1 Then votes *= (1L << frequency)

                If votes > bestVotes OrElse Not found OrElse (votes = bestVotes AndAlso frequency > bestFrequency) Then
                    bestVotes = votes
                    bestFrequency = frequency
                    found = True
                End If
            Next
            Return (bestVotes, bestFrequency)
        End Function

        ''' <summary>
        ''' Zweierlogarithmus des Verhältnisses der Stimmen von stärkster (strong) zu zweitstärkster (weak) Klasse:
        ''' positiv = stärkste Klasse liegt um so viele Verdopplungen vorn, negativ = hinten.
        ''' </summary>
        Private Shared Function RatioLog(strong As Long, weak As Long) As Integer
            Dim x As Integer
            If strong > 0 AndAlso strong < weak Then
                x = 0
                While strong < weak
                    strong *= 2 : x -= 1
                End While
                Return x
            End If
            If weak > 0 AndAlso weak <= strong Then
                x = -1
                While weak <= strong
                    weak *= 2 : x += 1
                End While
                Return x
            End If
            Return 5
        End Function

        ''' <summary>Geschlecht eines einzelnen Namensteils (ein Wort, ggf. mit Punkt = Abkürzung).</summary>
        Private Function SearchWord(word As String, isFirstName As Boolean, selectedCountryId As Integer) As Gender
            If word = "" Then Return Gender.Unisex

            Dim isAbbreviation As Boolean = word.Length >= 2 AndAlso word.EndsWith("."c)
            Dim baseWord As String = If(isAbbreviation, word.TrimEnd("."c), word)
            Dim similarForm As String = NameNormalizer.SimilarityForm(baseWord)
            Dim expandedKeys As HashSet(Of String) = NameNormalizer.ExpandedKeys(baseWord)

            ' Trefferqualität: 0 = Schreibweise passt, 1 = nur über Umlaut-Ersatzschreibung (ä = ae).
            ' "Muller" passt NICHT auf "Müller" (Original-Verhalten).
            Dim matches As New List(Of (Quality As Integer, Entry As NameEntry))
            For Each e As NameEntry In FindCandidates(word, isAbbreviation)
                If e.SimilarForms.Contains(similarForm) Then
                    matches.Add((0, e))
                ElseIf Not isAbbreviation Then
                    If expandedKeys.Overlaps(e.ExpandedKeys) Then matches.Add((1, e))
                Else
                    Dim hit As Boolean = False
                    For Each k As String In e.ExpandedKeys
                        For Each p As String In expandedKeys
                            If k.StartsWith(p, StringComparison.Ordinal) Then hit = True : Exit For
                        Next
                        If hit Then Exit For
                    Next
                    If hit Then matches.Add((1, e))
                End If
            Next
            If matches.Count = 0 Then Return Gender.NotFound

            ' Stimmen sammeln. Wird ein Treffer mit besserer Qualität gefunden, vergisst der Merker
            ' "gesehene Klassen" die bisherigen Treffer (die Stimmentabelle bleibt erhalten – wie im Original).
            Dim worstAcceptedQuality As Integer = 500
            Dim seenClasses As Integer = 0
            Dim lastClass As Gender = Gender.NotFound
            Dim bestVotes(6) As Long          ' je Klasse: höchste Stimmenzahl
            Dim bestFrequency(6) As Integer   ' ... und zugehörige Häufigkeit

            For Each m In matches
                If m.Quality > worstAcceptedQuality Then Continue For
                If m.Quality < worstAcceptedQuality Then
                    worstAcceptedQuality = m.Quality
                    seenClasses = 0
                End If

                lastClass = ClassOf(m.Entry.Code, isFirstName)
                If isAbbreviation Then
                    ' Eine Abkürzung kann nie "eindeutig" sein
                    If lastClass = Gender.Female Then lastClass = Gender.MostlyFemale
                    If lastClass = Gender.Male Then lastClass = Gender.MostlyMale
                    Dim n As Integer = word.Length
                    If n <= MaxUnisexAbbreviationLength OrElse
                       (n = MaxUnisexAbbreviationLength + 1 AndAlso
                        ((seenClasses And UnisexBit) <> 0 OrElse
                         ((seenClasses And MostlyFemaleBit) <> 0 AndAlso (seenClasses And MostlyMaleBit) <> 0))) Then
                        Return Gender.Unisex
                    End If
                End If

                Dim vote = CountVotes(m.Entry, selectedCountryId)
                Dim bit As Integer = ClassBit(lastClass)
                Dim idx As Integer = ClassIndex(bit)
                seenClasses = seenClasses Or bit
                If vote.Votes > bestVotes(idx) Then
                    bestVotes(idx) = vote.Votes
                    bestFrequency(idx) = vote.Frequency
                End If
            Next

            ' Stärkste und zweitstärkste Klasse bestimmen
            Dim topBit As Integer = 0
            Dim votes1 As Long = 0, votes2 As Long = 0
            Dim freq1 As Integer = 0, freq2 As Integer = 0
            For idx As Integer = 0 To 6
                Dim v As Long = bestVotes(idx)
                Dim f As Integer = bestFrequency(idx)
                If v > votes1 OrElse (v = votes1 AndAlso f > freq1) Then
                    topBit = 1 << idx
                    votes2 = votes1 : freq2 = freq1
                    votes1 = v : freq1 = f
                ElseIf v > votes2 OrElse (v = votes2 AndAlso f > freq2) Then
                    votes2 = v : freq2 = f
                End If
            Next

            If freq2 > 0 Then
                Dim ratioLogValue As Integer = RatioLog(votes1, votes2)
                Dim gap As Integer = freq1 - freq2
                If selectedCountryId >= 0 AndAlso IsOverwhelming(gap, ratioLogValue) Then
                    seenClasses = topBit                       ' nur die stärkste Klasse zählt
                ElseIf IsDominant(gap, ratioLogValue) Then
                    If topBit = FemaleBit OrElse topBit = MostlyFemaleBit Then
                        seenClasses = (seenClasses And Not (FemaleBit Or MaleBit Or MostlyMaleBit Or UnisexBit)) Or MostlyFemaleBit
                    ElseIf topBit = MaleBit OrElse topBit = MostlyMaleBit Then
                        seenClasses = (seenClasses And Not (FemaleBit Or MostlyFemaleBit Or MaleBit Or UnisexBit)) Or MostlyMaleBit
                    End If
                End If
            End If

            ' Endergebnis aus den gesehenen Klassen
            Dim feminine As Boolean = (seenClasses And (FemaleBit Or MostlyFemaleBit Or UnisexBit)) <> 0
            Dim masculine As Boolean = (seenClasses And (MaleBit Or MostlyMaleBit Or UnisexBit)) <> 0
            If feminine AndAlso masculine Then Return Gender.Unisex
            If (seenClasses And MostlyFemaleBit) <> 0 Then Return Gender.MostlyFemale
            If (seenClasses And MostlyMaleBit) <> 0 Then Return Gender.MostlyMale
            If seenClasses = FemaleBit Then Return Gender.Female
            If seenClasses = MaleBit Then Return Gender.Male
            Return lastClass
        End Function

        ' =============================================================================================
        '  Öffentliche Funktionen
        ' =============================================================================================

        Private Shared Function IsSeparator(c As Char) As Boolean
            Return c = " "c OrElse c = "-"c OrElse c = "."c
        End Function

        ''' <summary>Geschlecht eines Vornamens, auch mehrteilig ("Anna-Lena", "Hans Peter", "Dr. Karl").</summary>
        ''' <param name="firstName">Vorname(n)</param>
        ''' <param name="country">optional: Kurzcode ("D") oder englischer Name ("Germany"); bevorzugt dieses Land</param>
        ''' <param name="allowCouple">True: weiblicher + männlicher Vorname ergibt Couple statt Error</param>
        Public Function GetGender(firstName As String, Optional country As String = Nothing,
                                  Optional allowCouple As Boolean = False) As Gender
            Dim countryId As Integer = FindCountryId(country)
            Dim text As String = Regex.Replace(firstName, " +", " ").TrimEnd(" "c)
            If text.Length > MaxNameLength + 51 Then text = text.Substring(0, MaxNameLength + 51)
            If text = "" Then Return Gender.Unisex

            ' Enthält der Name Trennzeichen, wird zuerst der ganze Name nachgeschlagen
            ' (Doppelnamen wie "Jean-Claude" stehen teils im Wörterbuch).
            Dim k As Integer = 0
            While k < text.Length AndAlso Not IsSeparator(text(k))
                k += 1
            End While
            If k < text.Length AndAlso text(k) = "."c Then k += 1
            If k < text.Length Then
                Dim whole As Gender = SearchWord(text, False, countryId)
                If whole <> Gender.NotFound Then Return whole
            End If

            ' Sonst Wort für Wort; nur das erste Wort darf per "1F"/"1M" eindeutig sein.
            Dim seen As Integer = 0
            Dim result As Gender = Gender.NotFound
            Dim isFirst As Boolean = True
            Dim pos As Integer = 0
            While pos < text.Length
                Dim [end] As Integer = pos
                While [end] < text.Length AndAlso Not IsSeparator(text([end]))
                    [end] += 1
                End While
                If [end] < text.Length AndAlso text([end]) = "."c Then [end] += 1   ' Punkt gehört zum Wort

                If [end] > pos Then
                    result = SearchWord(text.Substring(pos, [end] - pos), isFirst, countryId)
                    isFirst = False
                    Select Case result
                        Case Gender.Female : seen = seen Or FemaleBit
                        Case Gender.MostlyFemale : seen = seen Or MostlyFemaleBit
                        Case Gender.Male : seen = seen Or MaleBit
                        Case Gender.MostlyMale : seen = seen Or MostlyMaleBit
                        Case Gender.Unisex : seen = seen Or UnisexBit
                        Case Gender.NotFound : seen = seen Or NotFoundBit
                        Case Else : seen = seen Or OtherBit
                    End Select
                End If

                pos = [end]
                While pos < text.Length AndAlso IsSeparator(text(pos))
                    pos += 1
                End While
            End While

            ' Wörter zusammenführen ("nicht gefunden" wie "Dr." wird dabei ignoriert)
            If (seen And FemaleBit) <> 0 AndAlso (seen And MaleBit) <> 0 Then
                Return If(allowCouple, Gender.Couple, Gender.Error)
            End If
            If (seen And FemaleBit) <> 0 Then Return Gender.Female
            If (seen And MaleBit) <> 0 Then Return Gender.Male
            If (seen And MostlyFemaleBit) <> 0 AndAlso (seen And MostlyMaleBit) = 0 Then Return Gender.MostlyFemale
            If (seen And MostlyMaleBit) <> 0 AndAlso (seen And MostlyFemaleBit) = 0 Then Return Gender.MostlyMale
            If (seen And (MostlyFemaleBit Or MostlyMaleBit Or UnisexBit)) <> 0 Then Return Gender.Unisex
            Return result
        End Function

        ''' <summary>
        ''' Sind zwei Vornamen dieselbe Person im Sinne von Kurz-/Langform ("Bill" / "William")
        ''' oder Abkürzung ("C." / "Carl", nur in dieser Richtung)?
        ''' </summary>
        ''' <returns>True/False, Nothing bei zu langem Namen</returns>
        Public Function CheckNickname(name1 As String, name2 As String) As Boolean?
            Dim a As String = Regex.Replace(name1, " +", " ").TrimEnd(" "c)
            Dim b As String = Regex.Replace(name2, " +", " ").TrimEnd(" "c)
            If a.Length > MaxNameLength OrElse b.Length > MaxNameLength Then Return Nothing
            If a = b Then Return True
            If a = "" OrElse b = "" Then Return False
            If a.IndexOfAny({" "c, "-"c}) >= 0 OrElse b.IndexOfAny({" "c, "-"c}) >= 0 Then Return False

            ' Abkürzung "C." passt auf "Carl"
            If a.Length >= 2 AndAlso a.EndsWith("."c) Then
                Dim letters As String = a.Substring(0, a.Length - 1)
                If b.Length > letters.Length Then
                    Dim abbreviationKeys As HashSet(Of String) = NameNormalizer.AllKeys(letters)
                    For Each key As String In NameNormalizer.AllKeys(b)
                        If abbreviationKeys.Contains(key.Substring(0, Math.Min(letters.Length, key.Length))) Then Return True
                    Next
                End If
            End If

            ' Kurzform/Langform: der kürzere Name steht in der Wörterbuchzeile zuerst
            If a.Length <= b.Length AndAlso IsNicknamePair(a, b) Then Return True
            If b.Length <= a.Length AndAlso IsNicknamePair(b, a) Then Return True
            Return False
        End Function

        Private Function IsNicknamePair(shortName As String, longName As String) As Boolean
            Dim longKeys As HashSet(Of String) = NameNormalizer.AllKeys(longName)
            For Each ks As String In NameNormalizer.AllKeys(shortName)
                For Each kl As String In longKeys
                    If _nicknamePairs.Contains(ks & vbTab & kl) Then Return True
                Next
            Next
            Return False
        End Function

    End Class
