Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.ApplicationServices
Imports System.IO
Imports Autodesk.AutoCAD.Geometry

''' <summary>Загружает определение блока из шаблона и задаёт параметры его вставки.</summary>
Public Class StyleCadastralBlock
    Inherits StyleCadastralObject
    Private _name As String
    Private _scale As Double
    Private _rotation As Double
    Private _annotative As AnnotativeStates
    Private _atribyteProperties As List(Of StyleCadastralAttributeBlock)
    ''' <summary>Задаёт начальное оформление блока с пустым именем, единичным масштабом и нулевым углом
    ''' поворота.</summary>
    Public Sub New()
        MyBase.New()
        _name = ""
        _scale = 1
        _rotation = 0
        _annotative = False
        _atribyteProperties = New List(Of StyleCadastralAttributeBlock)
    End Sub

    ''' <summary>Считывает имя, оформление, масштаб по оси X, поворот и аннотативность существующей вставки.</summary>
    ''' <param name="parentBlock">Вставка, свойства которой принимаются за образец.</param>
    ''' <remarks>Для последующего применения стиля задайте DBDrawing отдельно.</remarks>
    Public Sub New(parentBlock As BlockReference)
        NameBlock = parentBlock.Name
        Color = parentBlock.ColorIndex
        NameLayer = parentBlock.Layer
        TypeLine = parentBlock.Linetype
        ScaleTypeLine = parentBlock.LinetypeScale
        WeightLine = parentBlock.LineWeight
        ScaleBlock = parentBlock.ScaleFactors.X
        RotationBlock = parentBlock.Rotation
        AnnotativeBlock = parentBlock.Annotative
    End Sub

    ''' <summary>Имя определения блока в таблице блоков чертежа.</summary>
    Public Property NameBlock As String
        Get
            Return _name
        End Get
        Set(value As String)
            _name = value
        End Set
    End Property

    ''' <summary>Равномерный масштаб вставки по трём осям. При чтении образца берётся масштаб по X.</summary>
    Public Property ScaleBlock As Double
        Get
            Return _scale
        End Get
        Set(value As Double)
            _scale = value
        End Set
    End Property

    ''' <summary>Угол поворота вставки в радианах.</summary>
    Public Property RotationBlock As Double
        Get
            Return _rotation
        End Get
        Set(value As Double)
            _rotation = value
        End Set
    End Property

    ''' <summary>Состояние аннотативности, считываемое из вставки. Метод setStyle это свойство не изменяет.</summary>
    Public Property AnnotativeBlock As AnnotativeStates
        Get
            Return _annotative
        End Get
        Set(value As AnnotativeStates)
            _annotative = value
        End Set
    End Property
    '===========================================================================================================================
    ''' <summary>Заполняет стиль по данным шаблона, подготавливает слой и тип линии и пытается скопировать
    ''' определение блока из TemplateDWG.</summary>
    ''' <param name="arrayPropertyStyle">В строке 0 задаются ключи Layer, Name, LineType, Color, LineWidth,
    ''' LineScale и Scale, в строке 1 — их значения.</param>
    ''' <returns>False, если не заданы база, параметры или существующий XML-шаблон, а также при обработанной
    ''' ошибке AutoCAD. True означает завершение обработки.</returns>
    ''' <remarks>Копирование определения выполняется в активный чертёж. Успешное завершение метода не
    ''' гарантирует, что определение блока найдено. Вставка не создаётся.</remarks>
    Public Function createBlockStyle(ByRef arrayPropertyStyle As String(,)) As Boolean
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
                            Dim nameField As String = arrayPropertyStyle(0, i)
                            If IsNothing(nameField) = True Then Continue For
                            If nameField.Trim.Length = 0 Then Continue For
                            Dim value As String = arrayPropertyStyle(1, i)
                            If IsNothing(value) = True Then Continue For
                            If value.Trim.Length = 0 Then Continue For
                            If nameField Like "Layer" Then
                                'создаем новый слой
                                Dim layerObject As String = value
                                Dim acLyrTbl As LayerTable = acTrans.GetObject(DBDrawing.LayerTableId, OpenMode.ForRead)
                                Dim acLineTypTbl As LinetypeTable = acTrans.GetObject(DBDrawing.LinetypeTableId, OpenMode.ForRead)
                                'такого слоя нет
                                If acLyrTbl.Has(layerObject) = False Then
                                    'ищем настройки слоя
                                    Dim userPropertiesLayer As String(,) = {}
                                    Dim boolFindData As Boolean = CadastralTools.TemplateXML.FuncReadLayerPropertiesInfoToXML(TemplateXML, layerObject, userPropertiesLayer)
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
                                'создать блок
                            ElseIf nameField Like "Name" Then
                                Dim nameBlk As String = arrayPropertyStyle(1, i)
                                If nameBlk.Trim.Length > 0 Then
                                    Dim boolCopyBlock As Boolean = CopyBlockReferenceByDestDraw(TemplateDWG, nameBlk)
                                    If boolCopyBlock = True Then
                                        NameBlock = nameBlk
                                    End If
                                End If
                            ElseIf nameField Like "LineType" Then
                                If value Like "ПоСлою" Then
                                    TypeLine = "ByLayer"
                                ElseIf value Like "ПоБлоку" Then
                                    TypeLine = "ByBlock"
                                Else
                                    Dim acLineTypTbl As LinetypeTable = acTrans.GetObject(DBDrawing.LinetypeTableId, OpenMode.ForRead)
                                    If acLineTypTbl.Has(value) = False Then
                                        Dim userPropertiesTypeLine As String(,) = {}
                                        Dim boolFindData = CadastralTools.TemplateXML.FuncReadLineTypeInfoToXML(TemplateXML, value, userPropertiesTypeLine)
                                        Dim boolCreateTypeLine As Boolean = False
                                        If IsArray(userPropertiesTypeLine) = True Then
                                            Dim deskTypeLine As String = CadastralTools.MathFunction.findValueToArray2d(userPropertiesTypeLine, "DeskLineType", 0, 1)
                                            Dim patternTypeLineLayer As String = CadastralTools.MathFunction.findValueToArray2d(userPropertiesTypeLine, "CodeLineType", 0, 1)
                                            'описание линии (не обязательно)
                                            If IsNothing(deskTypeLine) = True Then
                                                deskTypeLine = value
                                            ElseIf deskTypeLine.Trim.Length = 0 Then
                                                deskTypeLine = value
                                            End If
                                            'сам шаблон линии
                                            If IsNothing(patternTypeLineLayer) = True Then
                                                Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesTypeLine, "DeskLineType", "Continuous", 0, 1)
                                            ElseIf patternTypeLineLayer.Trim.Length = 0 Then
                                                Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesTypeLine, "DeskLineType", "Continuous", 0, 1)
                                            Else
                                                Dim userLayerLineType As LinetypeTableRecord = AcadFunction.FuncCreateTypeLineByCode(value, deskTypeLine, patternTypeLineLayer)
                                                If IsNothing(userLayerLineType) = True Then
                                                    Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesTypeLine, "DeskLineType", "Continuous", 0, 1)
                                                ElseIf userLayerLineType.Id.IsNull = True Then
                                                    Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesTypeLine, "DeskLineType", "Continuous", 0, 1)
                                                End If
                                            End If
                                        Else
                                            TypeLine = "Continuous"
                                        End If
                                    Else
                                        TypeLine = value
                                    End If
                                End If
                            ElseIf nameField Like "Color" Then
                                Color = Val(value)
                                If Color < 0 Then Color = 0
                                If Color > 256 Then Color = 256
                            ElseIf nameField Like "LineWidth" Then
                                WeightLine = Val(value)
                            ElseIf nameField Like "LineScale" Then
                                ScaleTypeLine = Val(value)
                            ElseIf nameField Like "Scale" Then
                                ScaleBlock = Val(value)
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
    '===========================================================================================================================
    ''' <summary>Подготавливает слой, тип линии и определение блока по свойствам текущего экземпляра.</summary>
    ''' <returns>False при отсутствии DBDrawing или обработанной ошибке AutoCAD. True при завершении
    ''' транзакции.</returns>
    ''' <remarks>Для поиска недостающих ресурсов используются TemplateXML и TemplateDWG. Копирование блока
    ''' выполняется в активный чертёж. Результат копирования отдельно не проверяется.</remarks>
    Public Function createBlockStyle() As Boolean
        If IsNothing(DBDrawing) = True Then Return False
        Using acTrans As Transaction = DBDrawing.TransactionManager.StartTransaction()
            Try
                'создаем новый слой
                If IsNothing(NameLayer) = True Then NameLayer = "0"
                If NameLayer.Trim.Length = 0 Then NameLayer = "0"
                Dim acLyrTbl As LayerTable = acTrans.GetObject(DBDrawing.LayerTableId, OpenMode.ForRead)
                Dim acLineTypTbl As LinetypeTable = acTrans.GetObject(DBDrawing.LinetypeTableId, OpenMode.ForRead)
                'такого слоя нет
                If acLyrTbl.Has(NameLayer) = False Then
                    'ищем настройки слоя
                    Dim userPropertiesLayer As String(,) = {}
                    Dim boolFindData As Boolean = CadastralTools.TemplateXML.FuncReadLayerPropertiesInfoToXML(TemplateXML, NameLayer, userPropertiesLayer)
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
                        Dim createNewLayer As LayerTableRecord = createLayerRyArrayProperties(userPropertiesLayer)
                        If IsNothing(createNewLayer) = True Then
                            NameLayer = "0"
                        ElseIf createNewLayer.Id.IsNull = True Then
                            NameLayer = "0"
                        End If
                    Else
                        NameLayer = "0"
                    End If
                End If
                'копируем блок из внешнего файла
                Dim acBlkTbl As BlockTable = acTrans.GetObject(DBDrawing.BlockTableId, OpenMode.ForRead)
                If IsNothing(NameBlock) = False Then
                    If NameBlock.Trim.Length > 0 Then
                        Dim boolCopyBlock As Boolean = CopyBlockReferenceByDestDraw(TemplateDWG, NameBlock)
                    End If
                    'тип линии
                    If TypeLine Like "ПоСлою" Then
                        TypeLine = "ByLayer"
                    ElseIf TypeLine Like "ПоБлоку" Then
                        TypeLine = "ByBlock"
                    Else
                        Dim acLineTypeTbl As LinetypeTable = acTrans.GetObject(DBDrawing.LinetypeTableId, OpenMode.ForRead)
                        If acLineTypTbl.Has(TypeLine) = False Then
                            Dim userPropertiesTypeLine As String(,) = {}
                            Dim boolFindData = CadastralTools.TemplateXML.FuncReadLineTypeInfoToXML(TemplateXML, TypeLine, userPropertiesTypeLine)
                            Dim boolCreateTypeLine As Boolean = False
                            If IsArray(userPropertiesTypeLine) = True Then
                                Dim deskTypeLine As String = CadastralTools.MathFunction.findValueToArray2d(userPropertiesTypeLine, "DeskLineType", 0, 1)
                                Dim patternTypeLineLayer As String = CadastralTools.MathFunction.findValueToArray2d(userPropertiesTypeLine, "CodeLineType", 0, 1)
                                'описание линии (не обязательно)
                                If IsNothing(deskTypeLine) = True Then
                                    deskTypeLine = TypeLine
                                ElseIf deskTypeLine.Trim.Length = 0 Then
                                    deskTypeLine = TypeLine
                                End If
                                'сам шаблон линии
                                If IsNothing(patternTypeLineLayer) = True Then
                                    Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesTypeLine, "DeskLineType", "Continuous", 0, 1)
                                ElseIf patternTypeLineLayer.Trim.Length = 0 Then
                                    Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesTypeLine, "DeskLineType", "Continuous", 0, 1)
                                Else
                                    Dim userLayerLineType As LinetypeTableRecord = AcadFunction.FuncCreateTypeLineByCode(TypeLine, deskTypeLine, patternTypeLineLayer)
                                    If IsNothing(userLayerLineType) = True Then
                                        Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesTypeLine, "DeskLineType", "Continuous", 0, 1)
                                    ElseIf userLayerLineType.Id.IsNull = True Then
                                        Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesTypeLine, "DeskLineType", "Continuous", 0, 1)
                                    End If
                                End If
                            Else
                                TypeLine = "Continuous"
                            End If
                        End If
                    End If
                    acTrans.Commit()
                    Return True
                End If
            Catch ex As Autodesk.AutoCAD.Runtime.Exception
                Return False
            End Try
        End Using
    End Function
    '===========================================================================================================================
    ''' <summary>Применяет к вставке цвет, слой, тип линии, его масштаб, равномерный масштаб блока и поворот.</summary>
    ''' <param name="userBlock">Существующая вставка, открытая для записи в DBDrawing.</param>
    ''' <returns>False при отсутствии базы. True возможно и при пропуске вставки или частичном применении
    ''' свойств.</returns>
    ''' <remarks>Если слой или тип линии отсутствуют, используются слой 0 и Continuous. Масштаб применяется
    ''' только при положительном значении.</remarks>
    Function setStyle(ByRef userBlock As Autodesk.AutoCAD.DatabaseServices.BlockReference) As Boolean
        If IsNothing(DBDrawing) = True Then Return False
        If IsNothing(userBlock) = False Then
            Using acTrans As Transaction = DBDrawing.TransactionManager.StartTransaction()
                If userBlock.IsWriteEnabled = True Then
                    Try
                        'цвет
                        If Color > -1 And Color < 257 Then
                            userBlock.ColorIndex = Color
                        Else
                            userBlock.ColorIndex = 256
                        End If
                        'слой
                        Dim acLyrTbl As LayerTable = acTrans.GetObject(DBDrawing.LayerTableId, OpenMode.ForRead)
                        If acLyrTbl.Has(NameLayer) = True Then
                            userBlock.Layer = NameLayer
                        Else
                            userBlock.Layer = "0"
                        End If
                        'тип линии
                        Dim acLineTypTbl As LinetypeTable = acTrans.GetObject(DBDrawing.LinetypeTableId, OpenMode.ForRead)
                        If acLineTypTbl.Has(TypeLine) = True Then
                            userBlock.Linetype = TypeLine
                        Else
                            userBlock.Linetype = "Continuous"
                        End If
                        'масштаб типа линии
                        If ScaleTypeLine > 0 Then
                            userBlock.LinetypeScale = ScaleTypeLine
                        End If
                        'сасштаб блока
                        If ScaleBlock > 0 Then
                            Dim tempScale As Scale3d = New Scale3d(ScaleBlock, ScaleBlock, ScaleBlock)
                            userBlock.ScaleFactors = tempScale
                        End If
                        userBlock.Rotation = RotationBlock
                    Catch ex As Autodesk.AutoCAD.Runtime.Exception
                    End Try
                End If
                acTrans.Commit()
            End Using
        End If
        Return True
    End Function
    '=================================================================================================================
    ''' <summary>Копирует определение блока и его зависимости из файла DWG в таблицу блоков активного чертежа.</summary>
    ''' <param name="templateDWGFile">Путь к исходному DWG.</param>
    ''' <param name="NameBlock">Имя определения блока в шаблоне.</param>
    ''' <param name="boolReplace">True заменяет существующее определение, False оставляет его без изменений.</param>
    ''' <returns>True после выполнения копирования, включая пропуск дубликата. False при отсутствии блока,
    ''' активного документа или обработанной ошибке.</returns>
    ''' <remarks>Метод освобождает исходную базу после чтения. Экземпляр блока в пространстве модели не
    ''' создаётся.</remarks>
    Public Shared Function CopyBlockReferenceByDestDraw(ByVal templateDWGFile As String, ByVal NameBlock As String, Optional ByVal boolReplace As Boolean = False) As Boolean
        Dim result As Boolean = False
        Dim sourceDb As Database = New Database(False, True)
        Try
            sourceDb.ReadDwgFile(templateDWGFile, FileShare.Read, True, String.Empty)
            Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
            If acDoc Is Nothing Then Return False
            Dim destDb As Database = acDoc.Database
            Using sourceTr As Transaction = sourceDb.TransactionManager.StartTransaction()
                Dim acBlockTbl As BlockTable = sourceTr.GetObject(sourceDb.BlockTableId, OpenMode.ForRead)
                If Not acBlockTbl.Has(NameBlock) Then
                    sourceTr.Abort()
                    Return False
                End If
                Dim idBlk As ObjectId = acBlockTbl.Item(NameBlock)
                Dim objColID As New ObjectIdCollection()
                objColID.Add(idBlk)
                Dim iMap As New IdMapping()
                Dim cloning As DuplicateRecordCloning = If(boolReplace, DuplicateRecordCloning.Replace, DuplicateRecordCloning.Ignore)
                destDb.WblockCloneObjects(objColID, destDb.BlockTableId, iMap, cloning, False)
                sourceTr.Commit()
                result = True
            End Using
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
            ' Здесь можно записать в лог или вывести сообщение
            Dim ed As Editor = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument.Editor
            ed.WriteMessage(vbLf & "Ошибка копирования блока: " & ex.Message)
            result = False
        Catch ex As System.Exception
            result = False
        Finally
            ' Всегда закрываем внешнюю базу
            If sourceDb IsNot Nothing Then
                Try
                    sourceDb.CloseInput(True)
                Catch
                    'Dispose ниже всё равно должен выполниться, даже если CloseInput завершился ошибкой.
                Finally
                    sourceDb.Dispose()
                End Try
            End If
        End Try
        Return result
    End Function
End Class
