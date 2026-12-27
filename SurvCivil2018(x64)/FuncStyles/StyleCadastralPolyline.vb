Imports Autodesk.AutoCAD.Runtime
Imports Autodesk.AutoCAD.DatabaseServices

''' <summary>Настраивает слой, тип линии и оформление кадастровой полилинии.</summary>
Public Class StyleCadastralPolyline
    Inherits StyleCadastralObject
    Private _lineGWidth As Double

    ''' <summary>Задаёт базовые параметры оформления и нулевую постоянную ширину полилинии.</summary>
    Public Sub New()
        MyBase.New()
        _lineGWidth = 0
    End Sub

    ''' <summary>Считывает из полилинии базу чертежа, цвет, слой, тип и масштаб линии, вес линии и постоянную
    ''' ширину.</summary>
    ''' <param name="parentPolyline">Полилиния, оформление которой используется как образец.</param>
    Public Sub New(parentPolyline As Polyline)
        Color = parentPolyline.ColorIndex
        NameLayer = parentPolyline.Layer
        TypeLine = parentPolyline.Linetype
        ScaleTypeLine = parentPolyline.LinetypeScale
        WeightLine = parentPolyline.LineWeight
        LineGWidth = parentPolyline.ConstantWidth
        DBDrawing = parentPolyline.Database
    End Sub

    ''' <summary>Постоянная ширина полилинии в единицах чертежа. При нуле setStyle сохраняет текущую ширину.</summary>
    Public Property LineGWidth As Double
        Get
            Return _lineGWidth
        End Get
        Set(value As Double)
            _lineGWidth = value
        End Set
    End Property
    '===========================================================================================================================
    ''' <summary>Читает параметры оформления линии и при необходимости создаёт в DBDrawing недостающие слои и
    ''' типы линий по TemplateXML.</summary>
    ''' <param name="arrayPropertyStyle">В строке 0 задаются ключи Layer, Name, Color, LineWidth, LineScale и
    ''' LineGWidth, в строке 1 — их значения. Name задаёт имя типа линии.</param>
    ''' <returns>True после завершения транзакции. False при отсутствии базы, параметров, файла XML или при
    ''' обработанной ошибке AutoCAD.</returns>
    ''' <remarks>LineWidth задаёт вес линии, LineGWidth — постоянную ширину полилинии. Для применения
    ''' подготовленных параметров вызовите setStyle.</remarks>
    Public Function createLineStyle(ByRef arrayPropertyStyle As String(,)) As Boolean
        If IsNothing(DBDrawing) = True Then Return False
        If IsNothing(arrayPropertyStyle) = True Then Return False
        If arrayPropertyStyle.Length = 0 Then Return False
        If IsNothing(TemplateXML) = True Then Return False
        If IO.File.Exists(TemplateXML) = False Then Return False
        Using acTrans As Transaction = DBDrawing.TransactionManager.StartTransaction()
            Try
                If IsArray(arrayPropertyStyle) = True Then
                    If arrayPropertyStyle.GetUpperBound(1) > 0 Then
                        For i As Integer = 0 To arrayPropertyStyle.GetUpperBound(1)
                            If arrayPropertyStyle(0, i) Like "Layer" Then
                                'создаем новый слой
                                Dim layerObject As String = arrayPropertyStyle(1, i)
                                If IsNothing(layerObject) = True Then Continue For
                                If layerObject.Trim.Length = 0 Then Continue For
                                Dim acLyrTbl As LayerTable = acTrans.GetObject(DBDrawing.LayerTableId, OpenMode.ForRead)
                                Dim acLineTypTbl As LinetypeTable = acTrans.GetObject(DBDrawing.LinetypeTableId, OpenMode.ForRead)
                                'такого слоя нет
                                If acLyrTbl.Has(layerObject) = False Then
                                    'ищем настройки слоя
                                    Dim userPropertiesLayer As String(,) = {}
                                    Dim boolFindData As Boolean = CadastralTools.TemplateXML.FuncReadLayerPropertiesInfoToXML(TemplateXML, layerObject, userPropertiesLayer)
                                    ' В описании полигона может быть задано имя слоя без отдельной записи Layer.
                                    If Not boolFindData Then userPropertiesLayer = New String(,) {{"Name", "LineType"}, {layerObject, "Continuous"}}
                                    If IsArray(userPropertiesLayer) = True Then
                                        'назначаем тип линии для слоя
                                        Dim nameTypeLineLayer As String = CadastralTools.MathFunction.findValueToArray2d(userPropertiesLayer, "LineType", 0, 1)
                                        If IsNothing(nameTypeLineLayer) = True Then
                                            nameTypeLineLayer = "Continuous"
                                            Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesLayer, "DeskLineType", "Continuous", 0, 1)
                                        ElseIf nameTypeLineLayer.Trim.Length = 0 Then
                                            nameTypeLineLayer = "Continuous"
                                            Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesLayer, "DeskLineType", "Continuous", 0, 1)
                                        Else
                                            'загружаем тип линии
                                            If acLineTypTbl.Has(nameTypeLineLayer) = False Then
                                                Dim userPropertiesTypeLine As String(,) = {}
                                                boolFindData = CadastralTools.TemplateXML.FuncReadLineTypeInfoToXML(TemplateXML, nameTypeLineLayer, userPropertiesTypeLine)
                                                If IsArray(userPropertiesTypeLine) = True Then
                                                    Dim deskTypeLineLayer As String = CadastralTools.MathFunction.findValueToArray2d(userPropertiesLayer, "DeskLineType", 0, 1)
                                                    Dim patternTypeLineLayer As String = CadastralTools.MathFunction.findValueToArray2d(userPropertiesLayer, "CodeLineType", 0, 1)
                                                    If IsNothing(deskTypeLineLayer) = True Then
                                                        deskTypeLineLayer = nameTypeLineLayer
                                                    ElseIf deskTypeLineLayer.Trim.Length = 0 Then
                                                        deskTypeLineLayer = nameTypeLineLayer
                                                    ElseIf IsNothing(patternTypeLineLayer) = True Then
                                                        Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesLayer, "DeskLineType", "Continuous", 0, 1)
                                                    ElseIf patternTypeLineLayer.Trim.Length = 0 Then
                                                        Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesLayer, "DeskLineType", "Continuous", 0, 1)
                                                    Else
                                                        Dim userLayerLineType As LinetypeTableRecord = AcadFunction.FuncCreateTypeLineByCode(nameTypeLineLayer, deskTypeLineLayer, patternTypeLineLayer)
                                                        If IsNothing(userLayerLineType) = True Then
                                                            Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesLayer, "DeskLineType", "Continuous", 0, 1)
                                                        ElseIf userLayerLineType.Id.IsNull = True Then
                                                            Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesLayer, "DeskLineType", "Continuous", 0, 1)
                                                        End If
                                                    End If
                                                End If
                                            End If
                                        End If
                                    End If
                                    Dim createNewLayer As LayerTableRecord = createLayerRyArrayProperties(userPropertiesLayer)
                                    If IsNothing(createNewLayer) = False Then
                                        NameLayer = createNewLayer.Name
                                    End If
                                Else
                                    NameLayer = layerObject
                                End If
                                'создать тип линии
                            ElseIf arrayPropertyStyle(0, i) Like "Name" Then
                                Dim nameTypeLine As String = arrayPropertyStyle(1, i)
                                Dim acLineTypTbl As LinetypeTable = acTrans.GetObject(DBDrawing.LinetypeTableId, OpenMode.ForRead)
                                If acLineTypTbl.Has(nameTypeLine) = False Then
                                    Dim userPropertiesTypeLine As String(,) = {}
                                    Dim boolFindData As Boolean = CadastralTools.TemplateXML.FuncReadLineTypeInfoToXML(TemplateXML, nameTypeLine, userPropertiesTypeLine)
                                    If IsArray(userPropertiesTypeLine) = True Then
                                        Dim deskTypeLineLayer As String = CadastralTools.MathFunction.findValueToArray2d(userPropertiesTypeLine, "DeskLineType", 0, 1)
                                        Dim patternTypeLineLayer As String = CadastralTools.MathFunction.findValueToArray2d(userPropertiesTypeLine, "CodeLineType", 0, 1)
                                        If IsNothing(deskTypeLineLayer) = True Then
                                            deskTypeLineLayer = nameTypeLine
                                        ElseIf deskTypeLineLayer.Trim.Length = 0 Then
                                            deskTypeLineLayer = nameTypeLine
                                        ElseIf IsNothing(patternTypeLineLayer) = True Then
                                            Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesTypeLine, "DeskLineType", "Continuous", 0, 1)
                                        ElseIf patternTypeLineLayer.Trim.Length = 0 Then
                                            Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesTypeLine, "DeskLineType", "Continuous", 0, 1)
                                        Else
                                            ' Штрих нулевой длины в шаблоне линии обозначает точку.
                                            Dim userLayerLineType As LinetypeTableRecord = createTypeLineByCode(nameTypeLine, deskTypeLineLayer, patternTypeLineLayer)
                                            If IsNothing(userLayerLineType) = True Then
                                                nameTypeLine = "Continuous"
                                            ElseIf userLayerLineType.Id.IsNull = True Then
                                                nameTypeLine = "Continuous"
                                            End If
                                        End If
                                    Else
                                        nameTypeLine = "Continuous"
                                    End If
                                End If
                                TypeLine = nameTypeLine
                            ElseIf arrayPropertyStyle(0, i) Like "Color" Then
                                Color = Val(arrayPropertyStyle(1, i))
                                If Color < 0 Then Color = 0
                                If Color > 256 Then Color = 256
                            ElseIf arrayPropertyStyle(0, i) Like "LineWidth" Then
                                WeightLine = Val(arrayPropertyStyle(1, i))
                            ElseIf arrayPropertyStyle(0, i) Like "LineScale" Then
                                ScaleTypeLine = Val(arrayPropertyStyle(1, i))
                            ElseIf arrayPropertyStyle(0, i) Like "LineGWidth" Then
                                LineGWidth = Val(arrayPropertyStyle(1, i))
                            End If
                        Next i
                    End If
                End If
                acTrans.Commit()
                Return True
            Catch ex As Autodesk.AutoCAD.Runtime.Exception
                Return False
            End Try
        End Using
    End Function

    ''' <summary>Применяет оформление к примитиву, открывая свою транзакцию для доступа к таблицам чертежа.</summary>
    ''' <param name="lineObject">Примитив, открытый для записи. Положительная LineGWidth применяется только к
    ''' полилинии.</param>
    ''' <returns>False при отсутствии DBDrawing. True возможно и при пропуске объекта или частичном применении
    ''' свойств.</returns>
    ''' <remarks>При отсутствии заданного слоя используется слой 0, при отсутствии типа линии — Continuous.</remarks>
    Function setStyle(ByRef lineObject As Autodesk.AutoCAD.DatabaseServices.Entity) As Boolean
        If IsNothing(DBDrawing) = True Then Return False
        If IsNothing(lineObject) = False Then
            Using acTrans As Transaction = DBDrawing.TransactionManager.StartTransaction()
                If lineObject.IsWriteEnabled = True Then
                    Try
                        If Color > -1 And Color < 257 Then
                            lineObject.ColorIndex = Color
                        Else
                            lineObject.ColorIndex = 256
                        End If
                        Dim acLyrTbl As LayerTable = acTrans.GetObject(DBDrawing.LayerTableId, OpenMode.ForRead)
                        If acLyrTbl.Has(NameLayer) = True Then
                            lineObject.Layer = NameLayer
                        Else
                            lineObject.Layer = "0"
                        End If
                        Dim acLineTypTbl As LinetypeTable = acTrans.GetObject(DBDrawing.LinetypeTableId, OpenMode.ForRead)
                        If acLineTypTbl.Has(TypeLine) = True Then
                            lineObject.Linetype = TypeLine
                        Else
                            lineObject.Linetype = "Continuous"
                        End If
                        If ScaleTypeLine > 0 Then
                            lineObject.LinetypeScale = ScaleTypeLine
                        End If
                        If LineGWidth > 0 Then
                            If TypeOf lineObject Is Polyline Then
                                Dim pLine As Polyline = lineObject
                                pLine.ConstantWidth = LineGWidth
                            End If
                        End If
                        Try
                            If IsNumeric(WeightLine) = True Then
                                Dim weightValue As Integer = Convert.ToInt32(WeightLine)
                                If [Enum].IsDefined(GetType(LineWeight), weightValue) Then
                                    lineObject.LineWeight = CType(weightValue, LineWeight)
                                Else
                                    lineObject.LineWeight = CType(weightValue, LineWeight)
                                End If
                            ElseIf WeightLine Like "ПоСлою" Then
                                lineObject.LineWeight = LineWeight.ByLayer
                            ElseIf WeightLine Like "ПоБлоку" Then
                                lineObject.LineWeight = LineWeight.ByBlock
                            End If
                        Catch ex As Exception
                            lineObject.LineWeight = LineWeight.LineWeight020 ' 0.20мм
                        End Try
                    Catch ex As Autodesk.AutoCAD.Runtime.Exception
                    End Try
                End If
                acTrans.Commit()
            End Using
        End If
        Return True
    End Function
    '===========================================================================================================================
    ''' <summary>Применяет оформление к примитиву в транзакции вызывающего кода и записывает время операции в
    ''' PerfReport.</summary>
    ''' <param name="lineObject">Примитив, открытый для записи. Для полилинии дополнительно учитывается
    ''' положительная LineGWidth.</param>
    ''' <param name="acTrans">Действующая транзакция DBDrawing. Вызывающий код отвечает за её подтверждение или
    ''' отмену.</param>
    ''' <returns>False при отсутствии DBDrawing. True не гарантирует, что примитив был открыт для записи и все
    ''' параметры применены.</returns>
    ''' <remarks>Перегрузка предназначена для пакетной обработки. Собственная транзакция не открывается.</remarks>
    Function setStyle(ByRef lineObject As Autodesk.AutoCAD.DatabaseServices.Entity, ByVal acTrans As Transaction) As Boolean
        If IsNothing(DBDrawing) = True Then Return False
        If IsNothing(lineObject) = False Then
            PerfReport.Sw.Reset()
            PerfReport.Sw.Start()
            If lineObject.IsWriteEnabled = True Then
                Try
                    'цвет
                    If Color > -1 And Color < 257 Then
                        lineObject.ColorIndex = Color
                    Else
                        lineObject.ColorIndex = 256
                    End If
                    'слой
                    Dim acLyrTbl As LayerTable = acTrans.GetObject(DBDrawing.LayerTableId, OpenMode.ForRead)
                    If acLyrTbl.Has(NameLayer) = True Then
                        lineObject.Layer = NameLayer
                    Else
                        lineObject.Layer = "0"
                    End If
                    'тип линии
                    Dim acLineTypTbl As LinetypeTable = acTrans.GetObject(DBDrawing.LinetypeTableId, OpenMode.ForRead)
                    If acLineTypTbl.Has(TypeLine) = True Then
                        lineObject.Linetype = TypeLine
                    Else
                        lineObject.Linetype = "Continuous"
                    End If
                    'масштаб типа линии
                    If ScaleTypeLine > 0 Then
                        lineObject.LinetypeScale = ScaleTypeLine
                    End If
                    If LineGWidth > 0 Then
                        If TypeOf lineObject Is Polyline Then
                            Dim pLine As Polyline = lineObject
                            pLine.ConstantWidth = LineGWidth
                        End If
                    End If
                    Try
                        If IsNumeric(WeightLine) = True Then
                            Dim weightValue As Integer = Convert.ToInt32(WeightLine)
                            If [Enum].IsDefined(GetType(LineWeight), weightValue) Then
                                lineObject.LineWeight = CType(weightValue, LineWeight)
                            Else
                                lineObject.LineWeight = CType(weightValue, LineWeight)
                            End If
                        ElseIf WeightLine Like "ПоСлою" Then
                            lineObject.LineWeight = LineWeight.ByLayer
                        ElseIf WeightLine Like "ПоБлоку" Then
                            lineObject.LineWeight = LineWeight.ByBlock
                        End If
                    Catch ex As Exception
                        lineObject.LineWeight = LineWeight.LineWeight020 ' 0.20мм
                    End Try
                Catch ex As Autodesk.AutoCAD.Runtime.Exception
                End Try
            End If
            PerfReport.Sw.Stop()
            PerfReport.Add("setStyle", PerfReport.Sw.ElapsedTicks)
        End If
        Return True
    End Function
End Class
