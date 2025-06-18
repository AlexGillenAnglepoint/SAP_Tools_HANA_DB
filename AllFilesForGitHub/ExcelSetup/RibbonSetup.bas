Attribute VB_Name = "RibbonSetup"
Sub GetVisible_SAP(Optional control As IRibbonControl, Optional ByRef MakeVisible)
Const Show As Integer = 1
Const Hide As Integer = 0

Select Case control.ID
    Case "GroupA": MakeVisible = Show
    Case "aButton01": MakeVisible = Show
    Case "aButton02": MakeVisible = Show
    Case "aButton03": MakeVisible = Hide
    Case "aButton04": MakeVisible = Hide
    Case "aButton05": MakeVisible = Show
    Case "aButton06": MakeVisible = Show
    Case "aButton07": MakeVisible = Show
    Case "aButton08": MakeVisible = Show
    Case "aButton09": MakeVisible = Show
    Case "aButton10": MakeVisible = Hide

    Case "GroupB": MakeVisible = Show
    Case "bButton01": MakeVisible = Show
    Case "bButton02": MakeVisible = Hide
    Case "bButton03": MakeVisible = Hide
    Case "bButton04": MakeVisible = Hide
    Case "bButton05": MakeVisible = Hide
    Case "bButton06": MakeVisible = Hide
    Case "bButton07": MakeVisible = Hide
    Case "bButton08": MakeVisible = Hide
    Case "bButton09": MakeVisible = Hide
    Case "bButton10": MakeVisible = Hide

    Case "GroupC": MakeVisible = Hide
    Case "cButton01": MakeVisible = Hide
    Case "cButton02": MakeVisible = Hide
    Case "cButton03": MakeVisible = Hide
    Case "cButton04": MakeVisible = Hide
    Case "cButton05": MakeVisible = Hide
    Case "cButton06": MakeVisible = Hide
    Case "cButton07": MakeVisible = Hide
    Case "cButton08": MakeVisible = Hide
    Case "cButton09": MakeVisible = Hide
    Case "cButton10": MakeVisible = Hide

    Case "GroupD": MakeVisible = Hide
    Case "dButton01": MakeVisible = Hide
    Case "dButton02": MakeVisible = Hide
    Case "dButton03": MakeVisible = Hide
    Case "dButton04": MakeVisible = Hide
    Case "dButton05": MakeVisible = Hide
    Case "dButton06": MakeVisible = Hide
    Case "dButton07": MakeVisible = Hide
    Case "dButton08": MakeVisible = Hide
    Case "dButton09": MakeVisible = Hide
    Case "dButton10": MakeVisible = Hide
End Select
End Sub

Sub GetLabel_SAP(Optional ByVal control As IRibbonControl, Optional ByRef Labeling)
Select Case control.ID
    Case "CustomTabSAP": Labeling = "SAP Tools"
    
    Case "GroupA": Labeling = "Formatting"
    Case "GroupB": Labeling = "SAP Analysis"
    Case "GroupC": Labeling = "Operational"
    Case "GroupD": Labeling = "Tools"

    Case "aButton01": Labeling = "Create Gridlines"
    Case "aButton02": Labeling = "Create Table"
    Case "aButton03": Labeling = "Freeze Table Header"
    Case "aButton04": Labeling = "Filters on Table"
    Case "aButton05": Labeling = "Arial All"
    Case "aButton06": Labeling = "Select Cell A1"
    Case "aButton07": Labeling = "Remove Gridlines"
    Case "aButton08": Labeling = "Anglepoint Color Theme"
    Case "aButton09": Labeling = "Anglepoint Legacy Color Theme"
    Case "aButton10": Labeling = "Button"

    Case "bButton01": Labeling = "Create HANA Summary"
    Case "bButton02": Labeling = "Button"
    Case "bButton03": Labeling = "Button"
    Case "bButton04": Labeling = "Button"
    Case "bButton05": Labeling = "Button"
    Case "bButton06": Labeling = "Button"
    Case "bButton07": Labeling = "Button"
    Case "bButton08": Labeling = "Button"
    Case "bButton09": Labeling = "Button"
    Case "bButton10": Labeling = "Button"

    Case "cButton01": Labeling = "Button"
    Case "cButton02": Labeling = "Button"
    Case "cButton03": Labeling = "Button"
    Case "cButton04": Labeling = "Button"
    Case "cButton05": Labeling = "Button"
    Case "cButton06": Labeling = "Button"
    Case "cButton07": Labeling = "Button"
    Case "cButton08": Labeling = "Button"
    Case "cButton09": Labeling = "Button"
    Case "cButton10": Labeling = "Button"

    Case "dButton01": Labeling = "Button"
    Case "dButton02": Labeling = "Button"
    Case "dButton03": Labeling = "Button"
    Case "dButton04": Labeling = "Button"
    Case "dButton05": Labeling = "Button"
    Case "dButton06": Labeling = "Button"
    Case "dButton07": Labeling = "Button"
    Case "dButton08": Labeling = "Button"
    Case "dButton09": Labeling = "Button"
    Case "dButton10": Labeling = "Button"
End Select
End Sub

Sub GetImage_SAP(Optional control As IRibbonControl, Optional ByRef RibbonImage)
Select Case control.ID
    Case "aButton01": RibbonImage = "BordersAll"
    Case "aButton02": RibbonImage = "TableInsertDialog"
    Case "aButton03": RibbonImage = "FreezePanes"
    Case "aButton04": RibbonImage = "AutoFilterClassic"
    Case "aButton05": RibbonImage = "FontDialog"
    Case "aButton06": RibbonImage = "GoToMenuAccess"
    Case "aButton07": RibbonImage = "CreateFormBlankForm"
    Case "aButton08": RibbonImage = "SmartArtChangeColorsGallery"
    Case "aButton09": RibbonImage = "SmartArtChangeColorsGallery"
    Case "aButton10": RibbonImage = "ObjectPictureFill"

    Case "bButton01": RibbonImage = "MagicEightBall"
    Case "bButton02": RibbonImage = "ObjectPictureFill"
    Case "bButton03": RibbonImage = "ObjectPictureFill"
    Case "bButton04": RibbonImage = "ObjectPictureFill"
    Case "bButton05": RibbonImage = "ObjectPictureFill"
    Case "bButton06": RibbonImage = "ObjectPictureFill"
    Case "bButton07": RibbonImage = "ObjectPictureFill"
    Case "bButton08": RibbonImage = "ObjectPictureFill"
    Case "bButton09": RibbonImage = "ObjectPictureFill"
    Case "bButton10": RibbonImage = "ObjectPictureFill"

    Case "cButton01": RibbonImage = "ObjectPictureFill"
    Case "cButton02": RibbonImage = "ObjectPictureFill"
    Case "cButton03": RibbonImage = "ObjectPictureFill"
    Case "cButton04": RibbonImage = "ObjectPictureFill"
    Case "cButton05": RibbonImage = "ObjectPictureFill"
    Case "cButton06": RibbonImage = "ObjectPictureFill"
    Case "cButton07": RibbonImage = "ObjectPictureFill"
    Case "cButton08": RibbonImage = "ObjectPictureFill"
    Case "cButton09": RibbonImage = "ObjectPictureFill"
    Case "cButton10": RibbonImage = "ObjectPictureFill"

    Case "dButton01": RibbonImage = "ObjectPictureFill"
    Case "dButton02": RibbonImage = "ObjectPictureFill"
    Case "dButton03": RibbonImage = "ObjectPictureFill"
    Case "dButton04": RibbonImage = "ObjectPictureFill"
    Case "dButton05": RibbonImage = "ObjectPictureFill"
    Case "dButton06": RibbonImage = "ObjectPictureFill"
    Case "dButton07": RibbonImage = "ObjectPictureFill"
    Case "dButton08": RibbonImage = "ObjectPictureFill"
    Case "dButton09": RibbonImage = "ObjectPictureFill"
    Case "dButton10": RibbonImage = "ObjectPictureFill"
End Select
End Sub

Sub GetSize_SAP(Optional control As IRibbonControl, Optional ByRef Size)
Const Large As Integer = 1
Const Small As Integer = 0

Select Case control.ID
    Case "aButton01": Size = Large
    Case "aButton02": Size = Large
    Case "aButton03": Size = Large
    Case "aButton04": Size = Large
    Case "aButton05": Size = Small
    Case "aButton06": Size = Small
    Case "aButton07": Size = Small
    Case "aButton08": Size = Small
    Case "aButton09": Size = Small
    Case "aButton10": Size = Large

    Case "bButton01": Size = Large
    Case "bButton02": Size = Large
    Case "bButton03": Size = Large
    Case "bButton04": Size = Large
    Case "bButton05": Size = Large
    Case "bButton06": Size = Large
    Case "bButton07": Size = Large
    Case "bButton08": Size = Large
    Case "bButton09": Size = Large
    Case "bButton10": Size = Large

    Case "cButton01": Size = Large
    Case "cButton02": Size = Large
    Case "cButton03": Size = Large
    Case "cButton04": Size = Large
    Case "cButton05": Size = Large
    Case "cButton06": Size = Large
    Case "cButton07": Size = Large
    Case "cButton08": Size = Large
    Case "cButton09": Size = Large
    Case "cButton10": Size = Large

    Case "dButton01": Size = Large
    Case "dButton02": Size = Large
    Case "dButton03": Size = Large
    Case "dButton04": Size = Large
    Case "dButton05": Size = Large
    Case "dButton06": Size = Large
    Case "dButton07": Size = Large
    Case "dButton08": Size = Large
    Case "dButton09": Size = Large
    Case "dButton10": Size = Large
End Select
End Sub

Sub RunMacro_SAP(Optional control As IRibbonControl)
Select Case control.ID
    Case "aButton01": Application.Run "Macros.ApDataGridlines_SAP"
    Case "aButton02": Application.Run "Macros.ApTableFormat_SAP"
    Case "aButton03": Application.Run "FreezeTableHeader_SAP"
    Case "aButton04": Application.Run "DummyMacro_SAP"
    Case "aButton05": Application.Run "Macros.ArialAll_SAP"
    Case "aButton06": Application.Run "Macros.SelectA1Cell_SAP"
    Case "aButton07": Application.Run "RemoveGridlines_SAP"
    Case "aButton08": Application.Run "SetColorTemplate_SAP"
    Case "aButton09": Application.Run "LegacySetColorTemplate_SAP"
    Case "aButton10": Application.Run "DummyMacro"

    Case "bButton01": Application.Run "CreateHanaSummary03.RunHanaSummaryScriptAndImportTesting03"
    Case "bButton02": Application.Run "DummyMacro"
    Case "bButton03": Application.Run "DummyMacro"
    Case "bButton04": Application.Run "DummyMacro"
    Case "bButton05": Application.Run "DummyMacro"
    Case "bButton06": Application.Run "DummyMacro"
    Case "bButton07": Application.Run "DummyMacro"
    Case "bButton08": Application.Run "DummyMacro"
    Case "bButton09": Application.Run "DummyMacro"
    Case "bButton10": Application.Run "DummyMacro"

    Case "cButton01": Application.Run "DummyMacro"
    Case "cButton02": Application.Run "DummyMacro"
    Case "cButton03": Application.Run "DummyMacro"
    Case "cButton04": Application.Run "DummyMacro"
    Case "cButton05": Application.Run "DummyMacro"
    Case "cButton06": Application.Run "DummyMacro"
    Case "cButton07": Application.Run "DummyMacro"
    Case "cButton08": Application.Run "DummyMacro"
    Case "cButton09": Application.Run "DummyMacro"
    Case "cButton10": Application.Run "DummyMacro"

    Case "dButton01": Application.Run "Macros.addMargins"
    Case "dButton02": Application.Run "Macros.TableOfContents"
    Case "dButton03": Application.Run "Macros.ReduceFileSize"
    Case "dButton04": Application.Run "DummyMacro"
    Case "dButton05": Application.Run "DummyMacro"
    Case "dButton06": Application.Run "DummyMacro"
    Case "dButton07": Application.Run "DummyMacro"
    Case "dButton08": Application.Run "DummyMacro"
    Case "dButton09": Application.Run "DummyMacro"
    Case "dButton10": Application.Run "DummyMacro"
End Select
End Sub

Sub GetScreentip_SAP(Optional control As IRibbonControl, Optional ByRef Screentip)
Select Case control.ID
    Case "aButton01": Screentip = "Data Gridlines - Select range of cells then click this button. Creates anglepoint themed colors on gridlines."
    Case "aButton02": Screentip = "Format Table - Select range of cells then click this button. Creates and formats table with header and filters."
    Case "aButton03": Screentip = "Freezes Panes - Freezes the header cells of a table on current worksheet. "
    Case "aButton04": Screentip = "Table Filters - Adds a filter to table on current worksheet. "
    Case "aButton05": Screentip = "Arial All - Changes the font on entire workbook to arial. "
    Case "aButton06": Screentip = "Cell A1 = Puts the active cell on each worksheet to A1. "
    Case "aButton07": Screentip = "Remove Gridlines - Removes all gridlines from entire workbook (Excluding formatted tables)"
    Case "aButton08": Screentip = "Anglepoint Color Theme - Changes workbook theme to fit anglepoint colors. "
    Case "aButton09": Screentip = "Anglepoint Legacy Color Theme - Changes theme to old anglepoint colors. "
    Case "aButton10": Screentip = "Description"

    Case "bButton01": Screentip = "Create HANA Summary - Creates new sheet in workbook with summary of all HANA usage files in XML format. "
    Case "bButton02": Screentip = "Description"
    Case "bButton03": Screentip = "Description"
    Case "bButton04": Screentip = "Description"
    Case "bButton05": Screentip = "Description"
    Case "bButton06": Screentip = "Description"
    Case "bButton07": Screentip = "Description"
    Case "bButton08": Screentip = "Description"
    Case "bButton09": Screentip = "Description"
    Case "bButton10": Screentip = "Description"

    Case "cButton01": Screentip = "Description"
    Case "cButton02": Screentip = "Description"
    Case "cButton03": Screentip = "Description"
    Case "cButton04": Screentip = "Description"
    Case "cButton05": Screentip = "Description"
    Case "cButton06": Screentip = "Description"
    Case "cButton07": Screentip = "Description"
    Case "cButton08": Screentip = "Description"
    Case "cButton09": Screentip = "Description"
    Case "cButton10": Screentip = "Description"

    Case "dButton01": Screentip = "Description"
    Case "dButton02": Screentip = "Description"
    Case "dButton03": Screentip = "Description"
    Case "dButton04": Screentip = "Description"
    Case "dButton05": Screentip = "Description"
    Case "dButton06": Screentip = "Description"
    Case "dButton07": Screentip = "Description"
    Case "dButton08": Screentip = "Description"
    Case "dButton09": Screentip = "Description"
    Case "dButton10": Screentip = "Description"
End Select
End Sub
