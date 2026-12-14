' ========================================================================================
' Macro Name:   InsertGuides
' Purpose:      Interactively adds or clears precision guides (in centimeters) on the
'               active PowerPoint view (Slide Master, Custom Layout, or Normal Slide).
'
' Usage:        To use it, press Alt+F11 in PowerPoint, choose File > Import File, and
'               select the .bas file. Run InsertGuides.
'
' Modes:
'   V (Vertical)   - Inserts a vertical guide at a given cm distance from slide center
'                    (negative = left, positive = right).
'   H (Horizontal) - Inserts a horizontal guide at a given cm distance from slide center
'                    (negative = up, positive = down).
'   C (Center)     - Inserts both 1 vertical and 1 horizontal guide at the exact center.
'   M (Margin)     - Inserts 4 guides (top, bottom, left, right) measured inward in cm
'                    from the slide edges.
'   X (Clear)      - Prompts for confirmation and deletes all guides in the active view.
'
' Notes:
'   - Runs in a continuous loop until the user clicks Cancel or submits an empty input.
'   - Automatically detects whether the user is editing a Slide Master, a Custom Layout,
'     or the main presentation, and applies changes only to that active scope.
'   - Supports both comma (,) and period (.) decimal separators.
' ========================================================================================
Sub InsertGuides()
    Dim dirInput As String
    Dim distInput As String
    Dim cmVal As Double
    Dim ptPos As Single
    Dim ptMargin As Single
    Dim slideW As Single, slideH As Single
    Dim orientation As PpGuideOrientation
    Dim isMarginMode As Boolean
    Dim lastDir As String
    Dim targetGuides As Guides
    Dim viewName As String
    Dim confirmClear As VbMsgBoxResult
    Dim i As Long
    
    ' Set initial default option and read presentation dimensions (in points)
    lastDir = "V"
    slideW = ActivePresentation.PageSetup.SlideWidth
    slideH = ActivePresentation.PageSetup.SlideHeight
    
    Do
        isMarginMode = False
        
        ' --------------------------------------------------------------------------------
        ' STEP 0: Detect active view scope (Slide Master, Custom Layout, or Presentation)
        ' --------------------------------------------------------------------------------
        If ActiveWindow.ViewType = ppViewSlideMaster Then
            If TypeName(ActiveWindow.View.Slide) = "CustomLayout" Then
                Set targetGuides = ActiveWindow.View.Slide.Guides
                viewName = "active Custom Layout"
            Else
                Set targetGuides = ActivePresentation.SlideMaster.Guides
                viewName = "Slide Master"
            End If
        Else
            Set targetGuides = ActivePresentation.Guides
            viewName = "current presentation"
        End If
        
        ' --------------------------------------------------------------------------------
        ' STEP 1: Prompt user for guide mode (Cancel or empty string exits the loop)
        ' --------------------------------------------------------------------------------
        dirInput = Trim(UCase(InputBox("Enter guide mode (or click Cancel to finish):" & vbCrLf & _
            "V = Vertical (from center)" & vbCrLf & _
            "H = Horizontal (from center)" & vbCrLf & _
            "C = Center (1 vertical + 1 horizontal at center)" & vbCrLf & _
            "M = Margin (4 guides from slide edges)" & vbCrLf & _
            "X = Clear all guides in " & viewName, "Step 1: Guide Mode", lastDir)))
        If dirInput = "" Then Exit Do
        
        ' Handle immediate actions (Clear or Center) and set flags for distance-based modes
        If dirInput = "X" Or dirInput = "CLEAR" Then
            If targetGuides.Count = 0 Then
                MsgBox "There are no guides to clear in the " & viewName & ".", vbInformation
            Else
                confirmClear = MsgBox("Are you sure you want to delete all " & targetGuides.Count & " guide(s) in the " & viewName & "?", _
                    vbYesNo + vbExclamation + vbDefaultButton2, "Confirm Clear Guides")
                If confirmClear = vbYes Then
                    ' Loop backwards when deleting items from a collection
                    For i = targetGuides.Count To 1 Step -1
                        targetGuides.Item(i).Delete
                    Next i
                End If
            End If
            GoTo ContinueLoop
            
        ElseIf dirInput = "C" Or dirInput = "CENTER" Then
            ' Place vertical and horizontal guides at exact center coordinates
            targetGuides.Add ppVerticalGuide, slideW / 2
            targetGuides.Add ppHorizontalGuide, slideH / 2
            GoTo ContinueLoop
            
        ElseIf dirInput = "V" Or dirInput = "VERTICAL" Then
            orientation = ppVerticalGuide
            lastDir = "V"
            
        ElseIf dirInput = "H" Or dirInput = "HORIZONTAL" Then
            orientation = ppHorizontalGuide
            lastDir = "H"
            
        ElseIf dirInput = "M" Or dirInput = "MARGIN" Then
            isMarginMode = True
            lastDir = "M"
            
        Else
            MsgBox "Invalid input. Please enter V, H, C, M, or X.", vbExclamation
            GoTo ContinueLoop
        End If
        
        ' --------------------------------------------------------------------------------
        ' STEP 2: Prompt for distance in cm (tailored to Margin vs. Center-offset mode)
        ' --------------------------------------------------------------------------------
        If isMarginMode Then
            distInput = Trim(InputBox("Enter margin distance in cm from all 4 slide edges (or Cancel to finish):", "Step 2: Edge Margin (cm)", "1"))
        Else
            distInput = Trim(InputBox("Enter distance in cm from slide center (or Cancel to finish):" & vbCrLf & _
                "(Negative = Left / Up, Positive = Right / Down)", "Step 2: Distance from Center (cm)", "0"))
        End If
        
        If distInput = "" Then Exit Do
        
        ' Validate numeric input (supports local decimal separators via IsNumeric/CDbl)
        If Not IsNumeric(distInput) Then
            MsgBox "Please enter a valid number (for example: 1,5 or -2.5).", vbExclamation
            GoTo ContinueLoop
        End If
        
        cmVal = CDbl(distInput)
        
        ' --------------------------------------------------------------------------------
        ' STEP 3: Convert cm to PowerPoint points (1 in = 72 pt = 2.54 cm) & insert guide
        ' --------------------------------------------------------------------------------
        If isMarginMode Then
            ptMargin = cmVal * 72 / 2.54
            
            ' Ensure margin is positive and does not exceed half the slide dimensions
            If ptMargin < 0 Or ptMargin > (slideW / 2) Or ptMargin > (slideH / 2) Then
                MsgBox "Margin must be positive and smaller than half the slide size!", vbExclamation
                GoTo ContinueLoop
            End If
            
            ' Add Left, Right, Top, and Bottom margin guides
            targetGuides.Add ppVerticalGuide, ptMargin
            targetGuides.Add ppVerticalGuide, slideW - ptMargin
            targetGuides.Add ppHorizontalGuide, ptMargin
            targetGuides.Add ppHorizontalGuide, slideH - ptMargin
        Else
            ' Calculate top-left point coordinate from center-relative offset
            If orientation = ppVerticalGuide Then
                ptPos = (slideW / 2) + (cmVal * 72 / 2.54)
                If ptPos < 0 Or ptPos > slideW Then
                    MsgBox "Position is outside the slide width!", vbExclamation
                    GoTo ContinueLoop
                End If
            Else
                ptPos = (slideH / 2) + (cmVal * 72 / 2.54)
                If ptPos < 0 Or ptPos > slideH Then
                    MsgBox "Position is outside the slide height!", vbExclamation
                    GoTo ContinueLoop
                End If
            End If
            
            targetGuides.Add orientation, ptPos
        End If
        
ContinueLoop:
    Loop
End Sub
