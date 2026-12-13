Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.Runtime
Imports Autodesk.AutoCAD.Windows
Imports Autodesk.Civil.ApplicationServices

Imports CadastralTools

Public Class CreateTopographicSymbols
    '=============================================================================================
    'палитра с условными знаками (новая версия)
    <CommandMethod("ProjectCadastralSumbols")>
    Public Sub CreateTopographicSymbols()
        '=========================================================================================
        'инициализируем формы
        Dim PaletteTopoSumbol As TOPOSymbols = New TOPOSymbols
        Dim PaletteLandProject As TerritoryPlanProject = New TerritoryPlanProject
        Dim PaletteProperties As UserPropertiesTopoSymbols = New UserPropertiesTopoSymbols
        PaletteTopoSumbol.UserProperties = PaletteProperties
        Dim TOPO As PaletteSet = New Autodesk.AutoCAD.Windows.PaletteSet("Условные знаки")
        '========================================================================================
        Dim UserSize As Drawing.Size = New Drawing.Size(300, 800)
        TOPO.Size = UserSize
        TOPO.DockEnabled = DockSides.Left + DockSides.Right
        TOPO.AddVisual("Условные знаки", PaletteTopoSumbol, True)
        TOPO.AddVisual("Диспетчер проектов", PaletteLandProject, True)
        TOPO.AddVisual("Установки", PaletteProperties)
        TOPO.Visible = True
    End Sub
    '=============================================================================================
    'палитра с условными знаками (новая версия)
    <CommandMethod("CreareTopoSymbolTemplateXML")>
    Public Sub CreareTopoSymbolTemplateXML()
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim CivilDoc As CivilDocument = Autodesk.Civil.ApplicationServices.CivilApplication.ActiveDocument()
        Dim db As Database = acDoc.Database
        Try
            Dim strDWGName As String = acDoc.Name
            Dim objBase As Object = Application.GetSystemVariable("DWGTITLED")
            If System.Convert.ToInt16(objBase) > 0 Then
                Dim obj1 As Object = Application.GetSystemVariable("DBMOD")
                If Not (System.Convert.ToInt16(obj1) = 0) Then
                    acDoc.Database.SaveAs(strDWGName, True, DwgVersion.Current, acDoc.Database.SecurityParameters)
                End If
            End If
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
        End Try
        'находим папку с установленной программой она должна быть во вспомогательных файлах поддержки
        Dim generalDidectory As String = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
        Dim dictTemplates As Dictionary(Of String, String) = TemplateXML.readTemplatesXML(generalDidectory)
        If dictTemplates.Count > 0 Then
            Dim PutchFileTemplateXml As String = dictTemplates.ElementAt(0).Value
            Dim PutchFileTemplateDwg As String = PutchFileTemplateXml.Replace(".xml", ".dwg")
            If IO.File.Exists(PutchFileTemplateDwg) = True Then
                PutchFileTemplateXml = TOPOSymbols.createTemplateXML(PutchFileTemplateDwg)
                If IO.File.Exists(PutchFileTemplateXml) = True Then
                    MsgBox("Шаблон успешно создан!!!")
                End If
            End If
        Else
            MsgBox("Папка с установленной программой Civil3DToolsUtility, не найдена. Добавьте ее во вспомогательные файлы поддержки.")
            Exit Sub
        End If
    End Sub
End Class
