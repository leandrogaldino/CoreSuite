Imports System.Runtime.CompilerServices
Imports System.Windows.Forms
Imports CoreSuite.Services

Public Class CMessageBox

    ''' <summary>Gets the shared text settings. Configure these before creating components.</summary>
    Public Shared ReadOnly Property Localization As New CMessageBoxLocalizationOptions()

    ''' <summary>
    ''' Gets or sets the configuration options used by the CMessageBox.
    ''' </summary>
    ''' <remarks>
    ''' These options control the behavior, appearance and additional features of the
    ''' message box, including exception handling and email notifications.
    ''' </remarks>
    Public Shared Property Options As CMessageBoxOptions = New CMessageBoxOptions()

    ''' <summary>
    ''' Displays a message box with the specified message using the default information type.
    ''' </summary>
    ''' <param name="Message">
    ''' The text to display in the message box body.
    ''' </param>
    ''' <returns>
    ''' Returns the result of the user's interaction with the message box.
    ''' </returns>
    Public Shared Function Show(Message As String) As DialogResult
        Return Show(Message, Title:=Nothing, MessageType:=CMessageBoxType.Information)
    End Function

    ''' <summary>
    ''' Displays a message box with the specified message and custom title using the default information type.
    ''' </summary>
    ''' <param name="Message">
    ''' The text to display in the message box body.
    ''' </param>
    ''' <param name="Title">
    ''' The text displayed in the message box title bar.
    ''' </param>
    ''' <returns>
    ''' Returns the result of the user's interaction with the message box.
    ''' </returns>
    Public Shared Function Show(Message As String, Title As String) As DialogResult
        Return Show(Message, Title:=Title, MessageType:=CMessageBoxType.Information)
    End Function

    ''' <summary>
    ''' Displays a message box with the specified message type.
    ''' </summary>
    ''' <remarks>
    ''' The message type determines the visual appearance, icon and purpose of the message.
    ''' </remarks>
    ''' <param name="Message">
    ''' The text to display in the message box body.
    ''' </param>
    ''' <param name="MessageType">
    ''' The type of message to display.
    ''' </param>
    ''' <returns>
    ''' Returns the result of the user's interaction with the message box.
    ''' </returns>
    Public Shared Function Show(Message As String, MessageType As CMessageBoxType) As DialogResult
        Return Show(Message, Title:=Nothing, MessageType:=MessageType)
    End Function

    ''' <summary>
    ''' Displays an error message box associated with the specified exception.
    ''' </summary>
    ''' <remarks>
    ''' The provided exception details are used to display additional information about
    ''' the error that occurred.
    ''' </remarks>
    ''' <param name="Message">
    ''' The message displayed to the user describing the error.
    ''' </param>
    ''' <param name="Exception">
    ''' The exception associated with the error.
    ''' </param>
    ''' <param name="CallerLine">Line at the reporting call site.</param>
    ''' <param name="CallerMember">Member containing the reporting call.</param>
    ''' <param name="CallerFile">Source path supplied by the compiler. Only the file name is stored in CallerFile.</param>
    ''' <returns>
    ''' Returns the result of the user's interaction with the message box.
    ''' </returns>
    Public Shared Function Show(
        Message As String, Exception As Exception,
        <CallerLineNumber> Optional CallerLine As Integer = 0,
        <CallerMemberName> Optional CallerMember As String = Nothing,
        <CallerFilePath> Optional CallerFile As String = Nothing) As DialogResult
        Return Show(Message, Nothing, CMessageBoxType.Error, Exception,
                    CallerLine:=CallerLine, CallerMember:=CallerMember, CallerFile:=CallerFile)
    End Function

    ''' <summary>
    ''' Displays an error message box with a custom title and an associated exception.
    ''' </summary>
    ''' <remarks>
    ''' The provided exception details are used to display additional information about
    ''' the error that occurred.
    ''' </remarks>
    ''' <param name="Message">
    ''' The message displayed to the user describing the error.
    ''' </param>
    ''' <param name="Title">
    ''' The text displayed in the message box title bar.
    ''' </param>
    ''' <param name="Exception">
    ''' The exception associated with the error.
    ''' </param>
    ''' <param name="CallerLine">Line at the reporting call site.</param>
    ''' <param name="CallerMember">Member containing the reporting call.</param>
    ''' <param name="CallerFile">Source path supplied by the compiler. Only the file name is stored in CallerFile.</param>
    ''' <returns>
    ''' Returns the result of the user's interaction with the message box.
    ''' </returns>
    Public Shared Function Show(
        Message As String, Title As String, Exception As Exception,
        <CallerLineNumber> Optional CallerLine As Integer = 0,
        <CallerMemberName> Optional CallerMember As String = Nothing,
        <CallerFilePath> Optional CallerFile As String = Nothing) As DialogResult
        Return Show(Message, Title, CMessageBoxType.Error, Exception,
                    CallerLine:=CallerLine, CallerMember:=CallerMember, CallerFile:=CallerFile)
    End Function

    ''' <summary>
    ''' Displays an error message box with a custom title, error code and associated exception.
    ''' </summary>
    ''' <param name="Message">
    ''' The message displayed to the user describing the error.
    ''' </param>
    ''' <param name="Title">
    ''' The text displayed in the message box title bar.
    ''' </param>
    ''' <param name="ErrorCode">
    ''' The error code displayed above the message body.
    ''' </param>
    ''' <param name="Exception">
    ''' The exception associated with the error.
    ''' </param>
    ''' <param name="CallerLine">Line at the reporting call site.</param>
    ''' <param name="CallerMember">Member containing the reporting call.</param>
    ''' <param name="CallerFile">Source path supplied by the compiler. Only the file name is stored in CallerFile.</param>
    ''' <returns>
    ''' Returns the result of the user's interaction with the message box.
    ''' </returns>
    Public Shared Function Show(
        Message As String, Title As String, ErrorCode As String, Exception As Exception,
        <CallerLineNumber> Optional CallerLine As Integer = 0,
        <CallerMemberName> Optional CallerMember As String = Nothing,
        <CallerFilePath> Optional CallerFile As String = Nothing) As DialogResult
        Return Show(Message, Title, CMessageBoxType.Error, Exception, ErrorCode,
                    CallerLine:=CallerLine, CallerMember:=CallerMember, CallerFile:=CallerFile)
    End Function

    ''' <summary>
    ''' Displays a customized message box with the specified message type, title and optional exception details.
    ''' </summary>
    ''' <remarks>
    ''' This method is the main implementation used to display the CMessageBox.
    '''
    ''' The specified message type controls the visual appearance, icon and behavior of the message box.
    '''
    ''' When an exception or error code is provided, the message type must be set to
    ''' <see cref="CMessageBoxType.Error"/>.
    ''' </remarks>
    ''' <param name="Message">
    ''' The text to display in the message box body.
    ''' </param>
    ''' <param name="Title">
    ''' The text displayed in the message box title bar.
    ''' </param>
    ''' <param name="MessageType">
    ''' The type of message to display, defining its appearance and behavior.
    ''' </param>
    ''' <param name="Exception">
    ''' The exception associated with the error message. This parameter can only be specified
    ''' when <paramref name="MessageType"/> is <see cref="CMessageBoxType.Error"/>.
    ''' </param>
    ''' <param name="ErrorCode">
    ''' The error code displayed above the message body. This parameter can only be specified
    ''' when <paramref name="MessageType"/> is <see cref="CMessageBoxType.Error"/>.
    ''' </param>
    ''' <param name="CallerLine">Line at the reporting call site.</param>
    ''' <param name="CallerMember">Member containing the reporting call.</param>
    ''' <param name="CallerFile">Source path supplied by the compiler. Only the file name is stored in CallerFile.</param>
    ''' <returns>
    ''' Returns the result of the user's interaction with the message box.
    ''' </returns>
    ''' <exception cref="ArgumentException">
    ''' Thrown when an exception or error code is provided while the message type is different from
    ''' <see cref="CMessageBoxType.Error"/>.
    ''' </exception>
    Public Shared Function Show(
        Message As String, Title As String, MessageType As CMessageBoxType,
        Optional Exception As Exception = Nothing, Optional ErrorCode As String = Nothing,
        <CallerLineNumber> Optional CallerLine As Integer = 0,
        <CallerMemberName> Optional CallerMember As String = Nothing,
        <CallerFilePath> Optional CallerFile As String = Nothing) As DialogResult
        If Exception IsNot Nothing AndAlso MessageType <> CMessageBoxType.Error Then
            Throw New ArgumentException("The 'Exception' parameter can only be specified when 'MessageType' is 'Error'.", NameOf(Exception))
        End If

        If Not String.IsNullOrWhiteSpace(ErrorCode) AndAlso MessageType <> CMessageBoxType.Error Then
            Throw New ArgumentException("The 'ErrorCode' parameter can only be specified when 'MessageType' is 'Error'.", NameOf(ErrorCode))
        End If

        Using Frm As New FrmMessageBox(Options)
            Using Uc As New UcException()
                If MessageType = CMessageBoxType.Error AndAlso Exception IsNot Nothing Then
                    Dim Reporter As New ExceptionReporter()
                    Dim AdditionalInformations As New Dictionary(Of String, Object)(Options.AdditionalInformations)

                    If Not String.IsNullOrWhiteSpace(ErrorCode) Then
                        AdditionalInformations("ErrorCode") = ErrorCode
                    End If

                    Dim Report As ExceptionReport = ExceptionReporter.Capture(
                        Exception, Title, Message, AdditionalInformations,
                        CallerLine:=CallerLine, CallerMember:=CallerMember, CallerFile:=CallerFile)
                    Dim Json As String = Reporter.Serialize(Report)

                    Uc.TxtExceptionBody.Font = Options.MessageFont
                    Uc.TxtExceptionBody.ForeColor = Options.MessageForeColor
                    Uc.LblExceptionTitle.Text = Localization.ExceptionDetailsTitle
                    Uc.LblExceptionTitle.Font = Options.TitleFont
                    Uc.LblExceptionTitle.ForeColor = Options.TitleForeColor
                    Uc.LblFooter.Text = CMessageBox.Localization.FooterMessageExceptionDetailsPopup
                    Uc.TxtExceptionBody.Text = Json

                    If Options.ExceptionEmail Is Nothing Then
                        Uc.TlpContainer.RowStyles(2).SizeType = SizeType.Absolute
                        Uc.TlpContainer.RowStyles(2).Height = 0
                    End If

                    If Options.ShowExceptionDetails Then
                        Frm.CcException.HostedControl = Uc
                    End If

                    If Options.ExceptionEmail IsNot Nothing Then
                        Task.Run(Async Function()
                                     Try
                                         Await ExceptionReporter.SendEmailAsync(Json, Options.ExceptionEmail)
                                     Catch ex As Exception
                                     End Try
                                 End Function)
                    End If
                End If

                Frm.SetTitle(Title, MessageType)
                Frm.LblMessage.Text = Message

                If MessageType = CMessageBoxType.Error AndAlso Not String.IsNullOrWhiteSpace(ErrorCode) Then
                    Frm.LblErrorCode.Text = ErrorCode
                    Frm.LblErrorCode.Visible = True
                    Frm.TlpBody.RowStyles(0).SizeType = SizeType.Absolute
                    Frm.TlpBody.RowStyles(0).Height = 30
                Else
                    Frm.LblErrorCode.Visible = False
                    Frm.TlpBody.RowStyles(0).SizeType = SizeType.Absolute
                    Frm.TlpBody.RowStyles(0).Height = 0
                End If

                Frm.AllocateButtons(MessageType, Exception IsNot Nothing)
                Frm.SetMessageIcon(MessageType)

                Frm.AdjustDialogSize()
                Return Frm.ShowDialog()
            End Using
        End Using
    End Function

    ''' <summary>
    ''' Sends exception details by email using the configured SMTP settings.
    ''' </summary>
    ''' <remarks>
    ''' This method sends the serialized exception information through an SMTP server.
    '''
    ''' Before attempting to send the email, the method checks whether an active network
    ''' connection is available. If no connection is available, the email will not be sent.
    '''
    ''' Any exceptions that occur during the email sending process are handled internally
    ''' to prevent communication failures from affecting the main application flow.
    ''' </remarks>
    ''' <param name="EmailOptions">
    ''' Contains the SMTP configuration and email information required to send the message,
    ''' including sender, recipient, server, port, authentication credentials and security mode.
    ''' </param>
    ''' <param name="Json">
    ''' The serialized JSON content containing the exception details to be sent.
    ''' </param>
    ''' <returns>
    ''' Returns a task representing the asynchronous email sending operation.
    ''' </returns>
    Public Shared Async Function SendEmailAsync(EmailOptions As ExceptionEmailOptions, Json As String) As Task
        Try
            Dim Reporter As New ExceptionReporter()
            Await ExceptionReporter.SendEmailAsync(Json, EmailOptions)
        Catch ex As Exception
        End Try
    End Function
End Class
