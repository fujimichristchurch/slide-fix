Attribute VB_Name = "RefreshWordObjects"
' Refreshes the preview of every embedded Word object (the lyric slides).
' This is the macro that was confirmed to work on the author's Mac.
'
' What it does, per lyric slide: selects the object, opens it in Word, selects all the text,
' switches bold on and then off (this makes Word redraw its own preview in MS PGothic),
' and saves the Word document. It saves the presentation every 8 slides and pauses every
' 12 slides so you can close the open Word windows. Slides already done are tagged and skipped,
' so you can stop and run it again. ResetWordRefresh clears the tags.
'
' Use: Tools > Macro > Visual Basic Editor > File > Import File... > this file, then run
' RefreshAllWordObjects. Try it on a copy of the deck first.
Option Explicit

Private Const BATCH_SIZE As Long = 8
Private Const PAUSE_INTERVAL As Long = 12
Private Const TAG_NAME As String = "WORD_BOLD_REFRESHED"

'====================================================
' REFRESH ALL EMBEDDED WORD OBJECTS
'====================================================

Public Sub RefreshAllWordObjects()

    Dim sld As Slide
    Dim shp As Shape
    Dim wdDoc As Object

    Dim i As Long
    Dim j As Long

    Dim attempted As Long
    Dim done As Long
    Dim failed As Long
    Dim sinceSave As Long
    Dim sincePause As Long

    Dim errorText As String
    Dim totalSlides As Long

    On Error GoTo FatalError

    totalSlides = ActivePresentation.Slides.Count

    ' Set Normal view
    ActiveWindow.ViewType = ppViewNormal

    ActiveWindow.View.GotoSlide 1
    DoEvents

    For i = 1 To totalSlides

        ' Navigate to current slide
        ActiveWindow.View.GotoSlide i
        DoEvents

        Set sld = ActivePresentation.Slides(i)

        For j = 1 To sld.Shapes.Count

            Set shp = sld.Shapes(j)

            If shp.Type = msoEmbeddedOLEObject Then

                If shp.Tags(TAG_NAME) <> "1" Then

                    attempted = attempted + 1

                    Set wdDoc = Nothing
                    errorText = ""

                    On Error Resume Next
                    Err.Clear

                    ' SELECT OLE OBJECT FIRST

                    shp.Select

                    If Err.Number <> 0 Then
                        errorText = "Select object: " & Err.Description
                    End If

                    Err.Clear
                    DoEvents

                    ' ACTIVATE WORD OBJECT

                    If errorText = "" Then

                        shp.OLEFormat.Activate

                        If Err.Number <> 0 Then
                            errorText = "Activation: " & Err.Description
                        End If

                    End If

                    Err.Clear

                    ' GET WORD DOCUMENT

                    If errorText = "" Then

                        Set wdDoc = shp.OLEFormat.Object

                        If Err.Number <> 0 Then
                            errorText = "Get document: " & Err.Description

                        ElseIf wdDoc Is Nothing Then
                            errorText = "Word document is Nothing"

                        End If

                    End If

                    Err.Clear

                    ' SELECT ALL CONTENT

                    If errorText = "" Then

                        wdDoc.Content.Select

                        If Err.Number <> 0 Then
                            errorText = "Select content: " & Err.Description
                        End If

                    End If

                    Err.Clear

                    ' BOLD ON

                    If errorText = "" Then

                        wdDoc.Application.Selection.Font.Bold = True

                        If Err.Number <> 0 Then
                            errorText = "Bold ON: " & Err.Description
                        End If

                    End If

                    Err.Clear

                    ' BOLD OFF

                    If errorText = "" Then

                        wdDoc.Application.Selection.Font.Bold = False

                        If Err.Number <> 0 Then
                            errorText = "Bold OFF: " & Err.Description
                        End If

                    End If

                    Err.Clear

                    ' SAVE WORD DOCUMENT

                    If errorText = "" Then

                        wdDoc.Save

                        If Err.Number <> 0 Then
                            errorText = "Word Save: " & Err.Description
                        End If

                    End If

                    Err.Clear
                    On Error GoTo FatalError

                    ' RECORD RESULT

                    If errorText = "" Then

                        shp.Tags.Add TAG_NAME, "1"

                        done = done + 1

                        Debug.Print "SUCCESS - Slide " & i & _
                                    ", Object " & j

                    Else

                        failed = failed + 1

                        Debug.Print "FAILED - Slide " & i & _
                                    ", Object " & j & _
                                    ": " & errorText

                    End If

                    Set wdDoc = Nothing

                    On Error GoTo FatalError

                End If

            End If

        Next j

        ' SAVE EVERY 8 SLIDES

        sinceSave = sinceSave + 1

        If sinceSave >= BATCH_SIZE Then

            ActivePresentation.Save
            sinceSave = 0

        End If

        Debug.Print "Completed slide " & i & _
                    " of " & totalSlides

        ' PAUSE AFTER EVERY 12 SLIDES

        sincePause = sincePause + 1

        If sincePause >= PAUSE_INTERVAL Then

            ActivePresentation.Save

            sincePause = 0

            If i < totalSlides Then

                MsgBox "PAUSED AFTER SLIDE " & i & vbCrLf & vbCrLf & _
                       "Attempted: " & attempted & vbCrLf & _
                       "Successful: " & done & vbCrLf & _
                       "Failed: " & failed & vbCrLf & vbCrLf & _
                       "Close the open Word documents manually." & vbCrLf & _
                       "Click OK to continue.", _
                       vbInformation, "Word Refresh Pause"

            End If

        End If

    Next i

    ' FINAL SAVE

    ActivePresentation.Save

    MsgBox "PROCESSING COMPLETE" & vbCrLf & vbCrLf & _
           "Attempted: " & attempted & vbCrLf & _
           "Successfully processed: " & done & vbCrLf & _
           "Failed: " & failed, _
           vbInformation, "Word Object Refresh"

    Exit Sub

'====================================================
' FATAL ERROR
'====================================================

FatalError:

    On Error Resume Next

    ActivePresentation.Save

    MsgBox "PROCESSING STOPPED" & vbCrLf & vbCrLf & _
           "Slide: " & i & vbCrLf & _
           "Attempted: " & attempted & vbCrLf & _
           "Successful: " & done & vbCrLf & _
           "Failed: " & failed & vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, _
           vbCritical

End Sub


'====================================================
' RESET COMPLETION MARKS
'====================================================

Public Sub ResetWordRefresh()

    Dim sld As Slide
    Dim shp As Shape

    On Error GoTo ResetError

    For Each sld In ActivePresentation.Slides

        For Each shp In sld.Shapes

            If shp.Tags(TAG_NAME) <> "" Then
                shp.Tags.Delete TAG_NAME
            End If

        Next shp

    Next sld

    ActivePresentation.Save

    MsgBox "All completion marks cleared.", vbInformation

    Exit Sub

ResetError:

    MsgBox "Reset error: " & Err.Description, vbCritical

End Sub
