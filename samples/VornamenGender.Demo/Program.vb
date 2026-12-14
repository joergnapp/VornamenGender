' Beispielanwendung für die Bibliothek VornamenGender.
'
'   VornamenGender.Demo Anna-Lena
'   VornamenGender.Demo Andrea I
'   VornamenGender.Demo --nick Bill William
'   VornamenGender.Demo < namen.txt
Option Strict On

Imports VornamenGender

Module Program

    Private Const Usage As String =
"Aufruf:
  VornamenGender.Demo <Vorname> [Land]        Geschlecht bestimmen   (z. B. Anna-Lena  oder  Andrea I)
  VornamenGender.Demo --nick <Name1> <Name2>  Kurz-/Langform prüfen  (z. B. --nick Bill William)
  VornamenGender.Demo < namen.txt             Namen zeilenweise von der Standardeingabe lesen

Land: Kurzcode (D, I, USA ...) oder englischer Name (Germany, Italy ...)"

    Function Main(args As String()) As Integer
        Console.InputEncoding = Text.Encoding.UTF8
        Console.OutputEncoding = Text.Encoding.UTF8

        Try
            If args.Length = 0 AndAlso Console.IsInputRedirected Then
                Return ClassifyLines(Console.In)
            ElseIf args.Length = 3 AndAlso args(0) = "--nick" Then
                Return CompareNames(args(1), args(2))
            ElseIf (args.Length = 1 OrElse args.Length = 2) AndAlso Not args(0).StartsWith("-") Then
                Return Classify(args(0), If(args.Length = 2, args(1), Nothing))
            End If

            Console.Error.WriteLine(Usage)
            Return 1

        Catch ex As ArgumentException          ' z. B. unbekanntes Land
            Console.Error.WriteLine("Fehler: " & ex.Message)
            Return 2
        End Try
    End Function

    ''' <summary>Geschlecht eines Vornamens ausgeben.</summary>
    Private Function Classify(name As String, country As String) As Integer
        Dim g As Gender = GenderDb.Default.GetGender(name, country)
        Console.WriteLine($"{name}: {g.ToCode()} ({g.ToText()})")
        Return 0
    End Function

    ''' <summary>Jede nicht leere Zeile als Vorname auswerten.</summary>
    Private Function ClassifyLines(input As IO.TextReader) As Integer
        Dim line As String = input.ReadLine()
        While line IsNot Nothing
            If line.Trim() <> "" Then Classify(line.Trim(), Nothing)
            line = input.ReadLine()
        End While
        Return 0
    End Function

    ''' <summary>Prüfen, ob zwei Vornamen Kurz- und Langform voneinander sind.</summary>
    Private Function CompareNames(name1 As String, name2 As String) As Integer
        Dim result As Boolean? = GenderDb.Default.CheckNickname(name1, name2)
        If Not result.HasValue Then
            Console.Error.WriteLine("Fehler: Name zu lang (höchstens 40 Zeichen).")
            Return 2
        End If
        Console.WriteLine(If(result.Value, $"{name1} = {name2}", $"{name1} ≠ {name2}"))
        Return 0
    End Function

End Module
