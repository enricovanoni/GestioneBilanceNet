Public Class cls_GestBilancia

    Private _PortName As String
    Private _BaudRate As Integer
    Private _Parity As String
    Private _Handshake As Integer   ' Default "None" = 0
    Private _DataBits As Integer
    Private _StopBits As Integer    ' Default "One" = 0 // Valori accettati 0(One) - 1(One5) - 2(Two)
    Private _DtrEnable As Boolean
    Private _RtsEnable As Boolean

    Private _StringaInvio As String
    Private _StringaStabil As String
    Private _SimboloDec As String

    Private _Connessa As Boolean

    Public SerialeBilancia2 As New RJCP.IO.Ports.SerialPortStream()

    Private _isReadingWeight As Boolean     ' Variabile che indica se è in corso la lettura del peso da bilancia

    Public Property PortName As String
        Get
            Return _PortName
        End Get
        Set(value As String)
            _PortName = value
        End Set
    End Property

    Public Property BaudRate As Integer
        Get
            Return _BaudRate
        End Get
        Set(value As Integer)
            _BaudRate = value
        End Set
    End Property

    Public Property Parity As String
        Get
            Return _Parity
        End Get
        Set(value As String)
            _Parity = value
        End Set
    End Property

    Public Property Handshake As Integer
        Get
            Return _Handshake
        End Get
        Set(value As Integer)
            _Handshake = value
        End Set
    End Property

    Public Property DataBits As Integer
        Get
            Return _DataBits
        End Get
        Set(value As Integer)
            _DataBits = value
        End Set
    End Property

    Public Property StopBits As Integer
        Get
            Return _StopBits
        End Get
        Set(value As Integer)
            _StopBits = value
        End Set
    End Property

    Public Property DtrEnable As Boolean
        Get
            Return _DtrEnable
        End Get
        Set(value As Boolean)
            _DtrEnable = value
        End Set
    End Property

    Public Property RtsEnable As Boolean
        Get
            Return _RtsEnable
        End Get
        Set(value As Boolean)
            _RtsEnable = value
        End Set
    End Property

    Public Property StringaInvio As String
        Get
            Return _StringaInvio
        End Get
        Set(value As String)
            _StringaInvio = value
        End Set
    End Property

    Public Property StringaStabil As String
        Get
            Return _StringaStabil
        End Get
        Set(value As String)
            _StringaStabil = value
        End Set
    End Property

    Public Property SimboloDec As String
        Get
            Return _SimboloDec
        End Get
        Set(value As String)
            _SimboloDec = value
        End Set
    End Property

    Public ReadOnly Property Connessa As Boolean
        Get
            '_Connessa = SerialeBilancia2.IsOpen
            Return _Connessa
        End Get
    End Property

    Public ReadOnly Property IsReadingWeight As Boolean
        Get
            Return _isReadingWeight
        End Get
    End Property

    Public Sub impostaConnessioneBilancia()
        Try
            If _PortName <> "" Then
                'imposto i parametri di connessione sul oggetto SerialPort1
                SerialeBilancia2 = New RJCP.IO.Ports.SerialPortStream()
                SerialeBilancia2.PortName = $"COM{_PortName}"
                SerialeBilancia2.BaudRate = _BaudRate
                Select Case _Parity
                    Case "E"
                        SerialeBilancia2.Parity = RJCP.IO.Ports.Parity.Even
                    Case "O"
                        SerialeBilancia2.Parity = RJCP.IO.Ports.Parity.Odd
                    Case "N"
                        SerialeBilancia2.Parity = RJCP.IO.Ports.Parity.None
                    Case "M"
                        SerialeBilancia2.Parity = RJCP.IO.Ports.Parity.Mark
                    Case "S"
                        SerialeBilancia2.Parity = RJCP.IO.Ports.Parity.Space
                End Select
                'SerialeBilancia2.Handshake = RJCP.IO.Ports.Handshake.None
                SerialeBilancia2.Handshake = _Handshake
                SerialeBilancia2.DataBits = _DataBits
                'SerialeBilancia2.StopBits = RJCP.IO.Ports.StopBits.One
                Select Case _StopBits
                    Case 1
                        SerialeBilancia2.StopBits = RJCP.IO.Ports.StopBits.One
                    Case 2
                        SerialeBilancia2.StopBits = RJCP.IO.Ports.StopBits.One5
                    Case 3
                        SerialeBilancia2.StopBits = RJCP.IO.Ports.StopBits.Two
                End Select

                SerialeBilancia2.DtrEnable = _DtrEnable
                SerialeBilancia2.RtsEnable = _RtsEnable
            End If

        Catch ex As Exception
            MsgBox("Errore durante l'impostazione della bilancia : " & ex.Message)
        End Try

    End Sub

    Public Function testConnessioneBilancia() As String
        Dim Esito As String = ""
        _Connessa = False

        Try
            If _PortName <> "" Then
                SerialeBilancia2.Open()
                Esito = "Bilancia Connessa"
                _Connessa = True
                SerialeBilancia2.Close()
            Else
                Esito = "Bilancia Non configurata"
            End If

        Catch ex As Exception
            Esito = "Problema con la connessione alla bilancia - " & ex.Message
        End Try

        Return Esito
    End Function

    Public Sub LeggiPesoBilancia(ByRef Peso As Double)
        Dim StringaLetta As String
        Dim Fine As Boolean = False
        Dim MyPos As Integer = 0
        Dim Ris As String = ""
        Dim PesoStr As String = ""
        Dim err As String = ""

        Try
            ' Recupera tutti i dati disponibili.

            If _PortName > 0 Then
                ' *+ EV: 16/02/2022
                _isReadingWeight = True
                ' *- EV: 16/02/2022

                If Not SerialeBilancia2.IsOpen Then
                    SerialeBilancia2.Open()
                End If

                If _StringaInvio.Trim <> "" Then
                    SerialeBilancia2.Write(_StringaInvio & vbCr & vbLf)
                End If

                Dim posInizio As Integer = -1
                Dim posFine As Integer = -1

                'faccio 15 tentativi di lettura separati da 200 millisecondi
                For index As Integer = 1 To 35
                    Threading.Thread.Sleep(200)
                    StringaLetta = SerialeBilancia2.ReadExisting()

                    'se c'è la stringa di stabilità e comunque non c'è la lettera di instabilità (D) allora proseguo
                    If StringaLetta.IndexOf(_StringaStabil) >= 0 AndAlso StringaLetta.ToUpper().IndexOf("D") < 0 Then
                        'mi fermo alla prima cifra numerica
                        For indiceLettera As Integer = 0 To StringaLetta.Length
                            'se non ho ancora trovato il numero e sono in presenza di un numero...
                            If posInizio = -1 AndAlso Char.IsNumber(StringaLetta(indiceLettera)) Then
                                'da qui in poi c'è il numero letto
                                posInizio = indiceLettera
                            End If

                            'se ho trovato la posizione iniziale del numero allora posso testare la fine
                            If posInizio >= 0 Then
                                'se ho letto uno spazio o la "G" ho trovato la fine del numero
                                If Char.IsWhiteSpace(StringaLetta(indiceLettera)) Or StringaLetta.ToUpper()(indiceLettera) = "G" Then
                                    posFine = indiceLettera
                                    Exit For
                                End If
                            End If
                        Next
                        If posInizio >= 0 And posFine > 0 Then
                            'ho letto le posizioni del peso
                            PesoStr = StringaLetta.Substring(posInizio, posFine - posInizio)
                            PesoStr = PesoStr.Replace(_SimboloDec, ",")
                            Dim tmp As Double = Double.Parse(PesoStr)
                            Peso = tmp

                            Exit For
                        End If
                    End If
                Next

                SerialeBilancia2.Close()
                ' *+ EV: 16/02/2022
                _isReadingWeight = False
                ' *- EV: 16/02/2022
                Exit Sub

            End If

        Catch ex As Exception
            ' *+ EV: 16/02/2022
            _isReadingWeight = False
            ' *- EV: 16/02/2022
            Try
                If SerialeBilancia2.IsOpen Then
                    SerialeBilancia2.Close()
                End If
                'If Not IsNothing(Timer1) Then
                '    Timer1.Stop()
                'End If

            Catch ex2 As Exception
                MsgBox(err)
                'DXControls.DXGestioneErrori.erroreStandard(ex2, err)
            End Try

            'DXControls.DXGestioneErrori.erroreStandard(ex, err)

        End Try

    End Sub

    Public Sub Dispose()
        Try
            If SerialeBilancia2 IsNot Nothing Then
                If SerialeBilancia2.IsOpen Then
                    SerialeBilancia2.Close()
                End If
                SerialeBilancia2.Dispose()
            End If
        Catch ex As Exception
            ' Gestione dell'errore se necessario
            If SerialeBilancia2.IsOpen Then
                SerialeBilancia2.Close()
            End If
            MsgBox(ex.InnerException)
        End Try
    End Sub
End Class
