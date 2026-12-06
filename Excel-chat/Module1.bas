Option Explicit

' ==========================================
' Windows Winsock API
' ==========================================

Private Declare PtrSafe Function WSAStartup Lib "ws2_32.dll" ( _
    ByVal wVersionRequested As Integer, _
    ByRef lpWSAData As Any) As Long

Private Declare PtrSafe Function WSACleanup Lib "ws2_32.dll" () As Long

Private Declare PtrSafe Function socket Lib "ws2_32.dll" ( _
    ByVal af As Long, _
    ByVal socketType As Long, _
    ByVal protocol As Long) As LongPtr

Private Declare PtrSafe Function connect Lib "ws2_32.dll" ( _
    ByVal s As LongPtr, _
    ByRef name As Any, _
    ByVal namelen As Long) As Long

Private Declare PtrSafe Function recv Lib "ws2_32.dll" ( _
    ByVal s As LongPtr, _
    ByRef buf As Any, _
    ByVal length As Long, _
    ByVal flags As Long) As Long

Private Declare PtrSafe Function closesocket Lib "ws2_32.dll" ( _
    ByVal s As LongPtr) As Long

Private Declare PtrSafe Function MultiByteToWideChar Lib "kernel32.dll" ( _
    ByVal CodePage As Long, _
    ByVal dwFlags As Long, _
    ByRef lpMultiByteStr As Any, _
    ByVal cbMultiByte As Long, _
    ByVal lpWideCharStr As LongPtr, _
    ByVal cchWideChar As Long) As Long


' ==========================================
' Константы
' ==========================================

Private Const AF_INET As Long = 2
Private Const SOCK_STREAM As Long = 1
Private Const IPPROTO_TCP As Long = 6

Private Const INVALID_SOCKET As Long = -1
Private Const SOCKET_ERROR As Long = -1

Private Const CP_UTF8 As Long = 65001

Private Const SERVER_PORT As Long = 5000
Private Const BUFFER_SIZE As Long = 4096


' ==========================================
' Главная процедура
' ==========================================

Public Sub ReceiveMessages()

    Dim ws As Worksheet

    Dim sock As LongPtr
    Dim wsaData(0 To 511) As Byte
    Dim address(0 To 15) As Byte

    Dim buffer(0 To BUFFER_SIZE - 1) As Byte
    Dim received As Long

    Dim messageBytes() As Byte
    Dim messageLength As Long

    Dim messageNumber As Long
    Dim totalBytes As Long

    Dim i As Long
    Dim result As Long

    Dim message As String
    Dim started As Boolean

    On Error GoTo ErrorHandler

    ' Получаем лист.
    Set ws = ThisWorkbook.Worksheets("Сообщения")

    ' Заголовки таблицы.
    ws.Cells.Clear

    ws.Range("A1:E1").Value = Array( _
        "№", _
        "Сообщение", _
        "Байты", _
        "Время получения", _
        "Всего байт")

    ws.Rows(1).Font.Bold = True

    ' Запуск Winsock.
    result = WSAStartup(&H202, wsaData(0))

    If result <> 0 Then
        MsgBox "Не удалось запустить Winsock."
        Exit Sub
    End If

    started = True

    ' Создание TCP-сокета.
    sock = socket(AF_INET, SOCK_STREAM, IPPROTO_TCP)

    If sock = INVALID_SOCKET Then
        MsgBox "Не удалось создать сокет."
        GoTo CleanUp
    End If

    ' Адрес 127.0.0.1:5000.
    ' Структура sockaddr_in, 16 байт.

    address(0) = 2
    address(1) = 0

    ' Порт 5000 в сетевом порядке байтов.
    address(2) = 19
    address(3) = 136

    ' IP-адрес 127.0.0.1.
    address(4) = 127
    address(5) = 0
    address(6) = 0
    address(7) = 1

    ' Подключение к Python.
    result = connect(sock, address(0), 16)

    If result = SOCKET_ERROR Then
        MsgBox "Не удалось подключиться к Python." & vbCrLf & _
               "Сначала запусти sender.py."
        GoTo CleanUp
    End If

    MsgBox "Подключение установлено." & vbCrLf & _
           "Теперь вводи сообщения в Python."

    messageNumber = 0
    totalBytes = 0
    messageLength = 0

    ' Буфер для собираемых байтов.
    ReDim messageBytes(0 To 0)

    ' ======================================
    ' Основной цикл получения сообщений
    ' ======================================

    Do

        received = recv( _
            sock, _
            buffer(0), _
            BUFFER_SIZE, _
            0)

        If received <= 0 Then
            Exit Do
        End If

        ' Обрабатываем каждый полученный байт.
        For i = 0 To received - 1

            ' Конец сообщения.
            If buffer(i) = 10 Then

                ' Убираем CR, если сообщение завершилось CRLF.
                If messageLength > 0 Then
                    If messageBytes(messageLength - 1) = 13 Then
                        messageLength = messageLength - 1
                    End If
                End If

                ' Декодируем UTF-8.
                If messageLength > 0 Then

                    message = DecodeUTF8( _
                        messageBytes, _
                        messageLength)

                    ' Служебное сообщение завершения.
                    If message = "__END__" Then
                        GoTo CleanUp
                    End If

                    ' Записываем сообщение в Excel.
                    messageNumber = messageNumber + 1

                    totalBytes = totalBytes + messageLength

                    ws.Cells(messageNumber + 1, 1).Value = messageNumber
                    ws.Cells(messageNumber + 1, 2).Value = message
                    ws.Cells(messageNumber + 1, 3).Value = messageLength
                    ws.Cells(messageNumber + 1, 4).Value = Now
                    ws.Cells(messageNumber + 1, 5).Value = totalBytes

                    ws.Cells(messageNumber + 1, 4).NumberFormat = "hh:mm:ss"

                    ' Обновляем Excel.
                    DoEvents

                End If

                ' Начинаем собирать следующее сообщение.
                messageLength = 0

            Else

                ' Добавляем байт в буфер.
                ReDim Preserve messageBytes(0 To messageLength)

                messageBytes(messageLength) = buffer(i)

                messageLength = messageLength + 1

            End If

        Next i

    Loop

CleanUp:

    If sock <> INVALID_SOCKET Then
        closesocket sock
    End If

    If started Then
        WSACleanup
    End If

    Exit Sub

ErrorHandler:

    MsgBox "Ошибка: " & Err.Description

    Resume CleanUp

End Sub


' ==========================================
' Преобразование UTF-8 в строку VBA
' ==========================================

Private Function DecodeUTF8( _
    ByRef data() As Byte, _
    ByVal byteCount As Long) As String

    Dim charCount As Long
    Dim result As String

    If byteCount = 0 Then
        DecodeUTF8 = ""
        Exit Function
    End If

    ' Определяем количество символов.
    charCount = MultiByteToWideChar( _
        CP_UTF8, _
        0, _
        data(0), _
        byteCount, _
        0, _
        0)

    If charCount = 0 Then
        DecodeUTF8 = ""
        Exit Function
    End If

    ' Выделяем память под строку.
    result = String$(charCount, vbNullChar)

    ' Преобразуем UTF-8 в Unicode.
    MultiByteToWideChar _
        CP_UTF8, _
        0, _
        data(0), _
        byteCount, _
        StrPtr(result), _
        charCount

    DecodeUTF8 = result

End Function