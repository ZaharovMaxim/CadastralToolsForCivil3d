Imports Autodesk.AutoCAD.Runtime
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.ApplicationServices
Imports System.IO

''' <summary>Создаёт и применяет стиль мультивыноски, при необходимости копирует его из шаблона DWG.</summary>
Public Class StyleCadastralMLeader
    Inherits StyleCadastralObject
    Private _label As String
    Private _idStyle As ObjectId
    Private _textStyle As ObjectId
    Private _heightText As Double
    Private _sizeArraow As Double
    ''' <summary>Создаёт набор параметров без выбранных стилей. Начальная высота текста и размер стрелки равны
    ''' 2.</summary>
    Public Sub New()
        MyBase.New()
        _label = ""
        _idStyle = Nothing
        _textStyle = Nothing
        _heightText = 2
        _sizeArraow = 2
    End Sub

    ''' <summary>Копирует из мультивыноски идентификаторы стилей, высоту текста, размер стрелки, слой, цвет и
    ''' вес линии.</summary>
    ''' <param name="parentMleader">Мультивыноска, оформление которой используется как образец.</param>
    ''' <remarks>Перед применением укажите DBDrawing. Идентификаторы стилей принадлежат базе исходной
    ''' мультивыноски.</remarks>
    Public Sub New(parentMleader As MLeader)
        _idStyle = parentMleader.MLeaderStyle
        _textStyle = parentMleader.TextStyleId
        _heightText = parentMleader.TextHeight
        _sizeArraow = parentMleader.ArrowSize
        NameLayer = parentMleader.Layer
        Color = parentMleader.ColorIndex
        WeightLine = parentMleader.LineWeight
    End Sub

    ''' <summary>Текстовая метка, хранимая в экземпляре стиля. Метод setLeaderStyle не меняет содержимое
    ''' выноски.</summary>
    Public Property Label As String
        Get
            Return _label
        End Get
        Set(value As String)
            _label = value
        End Set
    End Property

    ''' <summary>Идентификатор стиля мультивыноски в словаре целевого чертежа.</summary>
    Public Property IDLeaderStyle As ObjectId
        Get
            Return _idStyle
        End Get
        Set(value As ObjectId)
            _idStyle = value
        End Set
    End Property

    ''' <summary>Идентификатор текстового стиля для надписи мультивыноски.</summary>
    Public Property TextStyleLeader As ObjectId
        Get
            Return _textStyle
        End Get
        Set(value As ObjectId)
            _textStyle = value
        End Set
    End Property

    ''' <summary>Высота текста выноски. Применяется при положительном значении.</summary>
    Public Property HeightTextLeader As Double
        Get
            Return _heightText
        End Get
        Set(value As Double)
            _heightText = value
        End Set
    End Property

    ''' <summary>Размер стрелки выноски. Применяется при положительном значении.</summary>
    Public Property SizeArrow As Double
        Get
            Return _sizeArraow
        End Get
        Set(value As Double)
            _sizeArraow = value
        End Set
    End Property

    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    ''' <summary>Ищет стиль мультивыноски в словаре MLeaderStyle указанного чертежа.</summary>
    ''' <param name="db">База чертежа для поиска.</param>
    ''' <param name="nameStyle">Имя стиля в словаре мультивыносок.</param>
    ''' <returns>Идентификатор найденного стиля либо ObjectId.Null при отсутствии записи или обработанной
    ''' ошибке AutoCAD.</returns>
    Public Shared Function getStyleId(ByRef db As Database, ByVal nameStyle As String) As ObjectId
        Dim result As ObjectId = Nothing
        Try
            Using acTrans As Transaction = db.TransactionManager.StartTransaction()
                Dim mlstyles As DBDictionary = acTrans.GetObject(db.MLeaderStyleDictionaryId, OpenMode.ForRead)
                result = mlstyles.Item(nameStyle)
            End Using
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
        End Try
        Return result
    End Function
    '===========================================================================================================================
    ''' <summary>Читает параметры мультивыноски, подготавливает слой и текстовый стиль и при необходимости
    ''' загружает стиль выноски из TemplateDWG.</summary>
    ''' <param name="arrayPropertiesLeader">В строке 0 хранятся имена полей, в строке 1 — значения. Поле Name
    ''' задаёт стиль выноски, TextStyle — стиль текста, TextHeight — высоту текста, ArrowSize — размер стрелки.</param>
    ''' <param name="parentLayer">Имя родительского слоя, которое добавляется перед значением поля Layer.
    ''' Пустая строка отключает префикс.</param>
    ''' <returns>False, если массив не задан. True означает завершение обработки, в ходе которой ошибки
    ''' отдельных полей могут быть пропущены.</returns>
    ''' <remarks>Перед вызовом задайте DBDrawing и пути к шаблонам. Копирование стиля выполняется в активный
    ''' чертёж. Метод не создаёт мультивыноску.</remarks>
    Public Function createStyleLeader(ByVal arrayPropertiesLeader As String(,), Optional ByVal parentLayer As String = "") As Boolean
        createStyleLeader = False
        Dim nameTypeLine As String = "Continuous"
        Dim nameObject As String = ""
        Dim deskObject As String = ""
        Dim arrayMaskLine As String() = Nothing
        If IsArray(arrayPropertiesLeader) = False Then Return False
        Using acTrans As Transaction = DBDrawing.TransactionManager.StartTransaction()
            For i As Integer = 0 To arrayPropertiesLeader.GetUpperBound(1)
                Dim nameField As String = arrayPropertiesLeader(0, i)
                Dim value As String = arrayPropertiesLeader(1, i)
                If IsNothing(nameField) = True Then Continue For
                If nameField.Trim.Length = 0 Then Continue For
                If IsNothing(value) = True Then Continue For
                If value.Trim.Length = 0 Then Continue For
                nameField = nameField.Trim
                value = value.Trim
                Try
                    'создаем слой
                    If nameField Like "Layer" Then
                        Dim acLyrTbl As LayerTable = acTrans.GetObject(DBDrawing.LayerTableId, OpenMode.ForRead)
                        NameLayer = parentLayer & value
                        If acLyrTbl.Has(NameLayer) = False Then
                            If parentLayer.Trim.Length > 0 Then
                                Dim acLyrTblRec As LayerTableRecord = Nothing
                                If acLyrTbl.Has(parentLayer) = True Then
                                    Dim oldId As ObjectId = acLyrTbl.Item(parentLayer)
                                    acLyrTblRec = acTrans.GetObject(oldId, OpenMode.ForRead)
                                Else
                                    Dim oldId As ObjectId = acLyrTbl.Item("0")
                                    acLyrTblRec = acTrans.GetObject(oldId, OpenMode.ForRead)
                                    NameLayer = value
                                End If
                                Dim colorLayer As Autodesk.AutoCAD.Colors.Color = Autodesk.AutoCAD.Colors.Color.FromColorIndex(Autodesk.AutoCAD.Colors.ColorMethod.ByAci, acLyrTblRec.Color.ColorIndex)
                                Dim idLayer As ObjectId = createLayer(NameLayer, acLyrTblRec.Color.ColorIndex, acLyrTblRec.LinetypeObjectId, acLyrTblRec.LineWeight)
                            Else
                                Dim arrayPropertiesLayer As String(,) = {}
                                If IO.File.Exists(TemplateXML) = True Then
                                    Dim boolFindLayerXML As Boolean = CadastralTools.TemplateXML.FuncReadLayerPropertiesInfoToXML(TemplateXML, value, arrayPropertiesLayer)
                                End If
                                Dim indexColor As Integer = 7
                                Dim nameLayerTypeLine As String = "Continuous"
                                Dim strDeskTypeLine As String = "Непрерывный"
                                Dim lineTypeCode As String = ""
                                Dim widthLineLayer As Integer = 20
                                Dim idLineType As ObjectId = Nothing
                                If arrayPropertiesLayer.Length > 0 Then
                                    For k As Integer = 0 To arrayPropertiesLayer.GetUpperBound(1)
                                        Dim nameLayerField As String = arrayPropertiesLayer(0, k)
                                        Dim valueLayer As String = arrayPropertiesLayer(1, k)
                                        If IsNothing(nameLayerField) = True Then Continue For
                                        If nameLayerField.Trim.Length = 0 Then Continue For
                                        If IsNothing(valueLayer) = True Then Continue For
                                        If valueLayer.Trim.Length = 0 Then Continue For
                                        nameLayerField = nameField.Trim
                                        valueLayer = valueLayer.Trim
                                        Select Case nameLayerField
                                            Case "Color"
                                                indexColor = Val(valueLayer)
                                                If indexColor <= 0 Then
                                                    indexColor = 7
                                                ElseIf indexColor >= 255 Then
                                                    indexColor = 7
                                                End If
                                            Case "LineType"
                                                Dim nameTypeLineLayer As String = valueLayer
                                                Dim acLineTypTbl As LinetypeTable = acTrans.GetObject(DBDrawing.LinetypeTableId, OpenMode.ForRead)
                                                If acLineTypTbl.Has(nameTypeLineLayer) = False Then
                                                    Dim userPropertiesTypeLine As String(,) = {}
                                                    Dim boolFindData = CadastralTools.TemplateXML.FuncReadLineTypeInfoToXML(TemplateXML, nameTypeLineLayer, userPropertiesTypeLine)
                                                    If IsArray(userPropertiesTypeLine) = True Then
                                                        Dim deskTypeLineLayer As String = CadastralTools.MathFunction.findValueToArray2d(userPropertiesTypeLine, "DeskLineType", 0, 1)
                                                        Dim patternTypeLineLayer As String = CadastralTools.MathFunction.findValueToArray2d(userPropertiesTypeLine, "CodeLineType", 0, 1)
                                                        If IsNothing(deskTypeLineLayer) = True Then
                                                            deskTypeLineLayer = nameTypeLineLayer
                                                        ElseIf deskTypeLineLayer.Trim.Length = 0 Then
                                                            deskTypeLineLayer = nameTypeLineLayer
                                                        End If
                                                        If IsNothing(patternTypeLineLayer) = True Then
                                                            Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesTypeLine, "DeskLineType", "Continuous", 0, 1)
                                                        ElseIf patternTypeLineLayer.Trim.Length = 0 Then
                                                            Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesTypeLine, "DeskLineType", "Continuous", 0, 1)
                                                        Else
                                                            Dim userLayerLineType As LinetypeTableRecord = AcadFunction.FuncCreateTypeLineByCode(nameTypeLineLayer, deskTypeLineLayer, patternTypeLineLayer)
                                                            If IsNothing(userLayerLineType) = True Then
                                                                Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesTypeLine, "DeskLineType", "Continuous", 0, 1)
                                                            ElseIf userLayerLineType.Id.IsNull = True Then
                                                                Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesTypeLine, "DeskLineType", "Continuous", 0, 1)
                                                            End If
                                                            idLineType = userLayerLineType.Id
                                                        End If
                                                    End If
                                                Else
                                                    idLineType = acLineTypTbl.Item(nameTypeLineLayer)
                                                End If
                                            Case "LineWidth"
                                                widthLineLayer = Val(value)
                                        End Select
                                    Next k
                                End If
                                Dim idLayer As ObjectId = createLayer(NameLayer, indexColor, idLineType, widthLineLayer)
                            End If
                        End If
                    ElseIf nameField Like "Name" Then
                        Dim boolCopyMleader As Boolean = False
                        Dim mlstyles As DBDictionary = acTrans.GetObject(DBDrawing.MLeaderStyleDictionaryId, OpenMode.ForRead)
                        Try
                            Dim idMleaderStyle As ObjectId = mlstyles.GetAt(value)
                            boolCopyMleader = False
                        Catch ex As Autodesk.AutoCAD.Runtime.Exception
                            boolCopyMleader = StyleCadastralMLeader.copyStyleMLeaderDestDraw(TemplateDWG, value, False)
                        End Try
                        If boolCopyMleader = True Then
                            Try
                                IDLeaderStyle = mlstyles.GetAt(value)
                            Catch ex As Autodesk.AutoCAD.Runtime.Exception
                                IDLeaderStyle = DBDrawing.MLeaderstyle
                            End Try
                        End If
                        'дескриптор объекта
                    ElseIf nameField Like "Description" Then
                        deskObject = value
                        'тип линии
                    ElseIf nameField Like "LineType" Then
                        If value Like "ПоСлою" Then
                            nameTypeLine = "ByLayer"
                        ElseIf nameTypeLine Like "ПоБлоку" Then
                            nameTypeLine = "ByBlock"
                        Else
                            Dim acLineTypTbl As LinetypeTable = acTrans.GetObject(DBDrawing.LinetypeTableId, OpenMode.ForRead)
                            If acLineTypTbl.Has(value) = False Then
                                Dim userPropertiesTypeLine As String(,) = {}
                                Dim boolFindData = CadastralTools.TemplateXML.FuncReadLineTypeInfoToXML(TemplateXML, value, userPropertiesTypeLine)
                                If IsArray(userPropertiesTypeLine) = True Then
                                    Dim deskTypeLineLayer As String = CadastralTools.MathFunction.findValueToArray2d(userPropertiesTypeLine, "DeskLineType", 0, 1)
                                    Dim patternTypeLineLayer As String = CadastralTools.MathFunction.findValueToArray2d(userPropertiesTypeLine, "CodeLineType", 0, 1)
                                    If IsNothing(deskTypeLineLayer) = True Then
                                        deskTypeLineLayer = value
                                    ElseIf deskTypeLineLayer.Trim.Length = 0 Then
                                        deskTypeLineLayer = value
                                    End If
                                    If IsNothing(patternTypeLineLayer) = True Then
                                        Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesTypeLine, "DeskLineType", "Continuous", 0, 1)
                                    ElseIf patternTypeLineLayer.Trim.Length = 0 Then
                                        Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesTypeLine, "DeskLineType", "Continuous", 0, 1)
                                    Else
                                        Dim userLayerLineType As LinetypeTableRecord = AcadFunction.FuncCreateTypeLineByCode(value, deskTypeLineLayer, patternTypeLineLayer)
                                        If IsNothing(userLayerLineType) = True Then
                                            Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesTypeLine, "DeskLineType", "Continuous", 0, 1)
                                        ElseIf userLayerLineType.Id.IsNull = True Then
                                            Dim boolWriteData As Boolean = CadastralTools.MathFunction.setValueToArray2d(userPropertiesTypeLine, "DeskLineType", "Continuous", 0, 1)
                                        End If
                                    End If
                                End If
                            End If
                        End If
                        'цвет
                    ElseIf nameField Like "Color" Then
                        Dim Color As Integer = Val(value)
                        If Color < 0 Then Color = 0
                        If Color > 255 Then Color = 255
                    ElseIf nameField Like "LineWidth" Then
                        If nameField Like "ПоСлою" Then
                            WeightLine = -1
                        ElseIf nameField Like "ПоБлоку" Then
                            WeightLine = -2
                        ElseIf nameField Like "ПоУмолчанию" Then
                            WeightLine = -3
                        Else
                            WeightLine = Val(value)
                        End If
                    ElseIf nameField Like "LineScale" Then
                        ScaleTypeLine = Val(value)
                        If ScaleTypeLine <= 0 Then
                            ScaleTypeLine = 1
                        End If
                    ElseIf nameField Like "TextStyle" Then
                        Dim acTextStyleTbl As TextStyleTable = acTrans.GetObject(DBDrawing.TextStyleTableId, OpenMode.ForRead)
                        If acTextStyleTbl.Has(value) = False Then
                            Dim arrayPropertiesTextStyle As String(,) = {}
                            Dim boolFindTextStyle As Boolean = CadastralTools.TemplateXML.FuncReadTextStylePropertiesInfoToXML(TemplateXML, value, arrayPropertiesTextStyle)
                            Dim idTextStyle As ObjectId = Nothing
                            If arrayPropertiesTextStyle.Length > 0 Then
                                idTextStyle = createTextStyleByArrayProperties(DBDrawing, arrayPropertiesTextStyle)
                            End If
                            If IsNothing(idTextStyle) = True Then
                                idTextStyle = DBDrawing.Textstyle
                            End If
                            If idTextStyle.IsNull = True Then
                                idTextStyle = DBDrawing.Textstyle
                            End If
                            TextStyleLeader = idTextStyle
                        Else
                            TextStyleLeader = acTextStyleTbl.Item(value)
                        End If
                    ElseIf nameField Like "TextHeight" Then
                        HeightTextLeader = Val(value)
                    ElseIf nameField Like "ArrowSize" Then
                        SizeArrow = value
                    End If
                Catch ex As System.Exception
                End Try
            Next i
            acTrans.Commit()
        End Using
        Return True
    End Function
    '===========================================================================================================================
    ''' <summary>Применяет к существующей мультивыноске оформление линии, стиль выноски, текстовый стиль,
    ''' высоту текста и размер стрелки.</summary>
    ''' <param name="entityLeader">Мультивыноска из DBDrawing с действующим ObjectId, открытая для записи.</param>
    ''' <returns>False при отсутствии базы, объекта или действующего идентификатора. Итоговое True возможно и
    ''' после пропуска свойств либо перехваченной ошибки.</returns>
    ''' <remarks>Текст и положение выноски метод не задаёт. При отсутствии слоя или типа линии используются
    ''' слой 0 и Continuous.</remarks>
    Public Function setLeaderStyle(ByRef entityLeader As MLeader) As Boolean
        If DBDrawing Is Nothing OrElse entityLeader Is Nothing Then Return False
        If entityLeader.Id.IsNull OrElse entityLeader.Id.IsErased Then Return False
        Using acTrans As Transaction = DBDrawing.TransactionManager.StartTransaction()
            If entityLeader.IsWriteEnabled = True Then
                Try
                    Dim mleader As MLeader
                    ' Если объект уже открыт на запись в этой транзакции — используем его напрямую
                    If entityLeader.IsWriteEnabled Then
                        mleader = entityLeader
                    Else
                        ' Иначе открываем на запись
                        Dim errStr As String = ""
                        Dim obj As DBObject = AcadDataBase.OpenForWriteObject(acTrans, entityLeader.Id, errStr)
                        mleader = TryCast(obj, MLeader)
                        If mleader Is Nothing Then
                            acTrans.Abort()
                            Return False
                        End If
                    End If
                    If Not mleader.IsWriteEnabled Then
                        acTrans.Abort()
                        Return False
                    End If
                    'меняем цвет
                    If Color > -1 And Color < 257 Then
                        mleader.ColorIndex = Color
                    Else
                        mleader.ColorIndex = 256
                    End If
                    'меняем слой
                    Dim acLyrTbl As LayerTable = acTrans.GetObject(DBDrawing.LayerTableId, OpenMode.ForRead)
                    If acLyrTbl.Has(NameLayer) = True Then
                        mleader.Layer = NameLayer
                    Else
                        mleader.Layer = "0"
                    End If
                    'меняем тип линии
                    Dim acLineTypTbl As LinetypeTable = acTrans.GetObject(DBDrawing.LinetypeTableId, OpenMode.ForRead)
                    If acLineTypTbl.Has(TypeLine) = True Then
                        mleader.Linetype = TypeLine
                    Else
                        mleader.Linetype = "Continuous"
                    End If
                    'меняем масштаб линии
                    If ScaleTypeLine > 0 Then
                        mleader.LinetypeScale = ScaleTypeLine
                    End If
                    'меняем толщину линии
                    Try
                        If IsNumeric(WeightLine) = True Then
                            Dim weightValue As Integer = Convert.ToInt32(WeightLine)
                            If [Enum].IsDefined(GetType(LineWeight), weightValue) Then
                                mleader.LineWeight = CType(weightValue, LineWeight)
                            Else
                                mleader.LineWeight = CType(weightValue, LineWeight)
                            End If
                        ElseIf WeightLine Like "ПоСлою" Then
                            mleader.LineWeight = LineWeight.ByLayer
                        ElseIf WeightLine Like "ПоБлоку" Then
                            mleader.LineWeight = LineWeight.ByBlock
                        End If
                    Catch ex As Exception
                        mleader.LineWeight = LineWeight.LineWeight020 ' 0.20мм
                    End Try
                    'стиль текста
                    If IsNothing(TextStyleLeader) = False Then
                        If TextStyleLeader.IsNull = False Then
                            mleader.TextStyleId = TextStyleLeader
                            Dim tempMText As MText = mleader.MText
                            tempMText.TextStyleId = TextStyleLeader
                        End If
                    End If
                    'высота текста
                    If HeightTextLeader > 0 Then
                        mleader.TextHeight = HeightTextLeader
                    End If
                    'размер стрелки
                    If SizeArrow > 0 Then
                        mleader.ArrowSize = SizeArrow
                    End If
                    'стиль мультивыноски
                    If IsNothing(IDLeaderStyle) = False Then
                        If IDLeaderStyle.IsNull = False Then
                            mleader.MLeaderStyle = IDLeaderStyle
                        End If
                    End If
                    ' Возвращаем объект через ByRef (если он был переоткрыт)
                    entityLeader = mleader
                    setLeaderStyle = True
                Catch ex As Autodesk.AutoCAD.Runtime.Exception
                    setLeaderStyle = False
                Catch ex As System.Exception
                    setLeaderStyle = False
                End Try
            End If
            acTrans.Commit()
        End Using
        Return True
    End Function
    '===========================================================================================================
    ''' <summary>Находит стиль мультивыноски в DWG-шаблоне без учёта регистра и копирует его в словарь
    ''' активного чертежа.</summary>
    ''' <param name="templateDwg">Путь к исходному DWG.</param>
    ''' <param name="NameMLeaderStyle">Имя стиля мультивыноски в шаблоне.</param>
    ''' <param name="boolReplase">True заменяет одноимённый стиль, False сохраняет существующее определение.</param>
    ''' <returns>True, если в таблице сопоставления объектов есть непустой идентификатор назначения. False,
    ''' если стиль не найден, нет активного документа или копирование не подтверждено.</returns>
    Public Shared Function copyStyleMLeaderDestDraw(ByVal templateDwg As String, ByVal NameMLeaderStyle As String, Optional boolReplase As Boolean = False) As Boolean
        copyStyleMLeaderDestDraw = False
        Dim sourceDb As Database = New Database(False, True)

        Try
            sourceDb.ReadDwgFile(templateDwg, FileShare.Read, True, String.Empty)
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
            ' Здесь можно залогировать ex.ErrorStatus (например, eFileNotFound)
            sourceDb.Dispose()
            Return False
        End Try
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        If acDoc Is Nothing Then
            Return False
        End If
        Dim destDb As Database = acDoc.Database
        Try
            Dim MLeaderStyleCollection As ObjectIdCollection = New ObjectIdCollection()
            Using sourceTr As Transaction = sourceDb.TransactionManager.StartTransaction()
                Dim acMleaderStyleTbl As DBDictionary =
                sourceTr.GetObject(sourceDb.MLeaderStyleDictionaryId, OpenMode.ForRead)
                For Each entry As DBDictionaryEntry In acMleaderStyleTbl
                    If String.Equals(entry.Key, NameMLeaderStyle, StringComparison.OrdinalIgnoreCase) Then
                        MLeaderStyleCollection.Add(entry.Value)
                        Exit For
                    End If
                Next
                If MLeaderStyleCollection.Count = 0 Then Return False
                ' commit не обязателен — только читали; можно и без него
                ' sourceTr.Commit()
            End Using
            If MLeaderStyleCollection.Count = 0 Then Return False
            Dim destDictId As ObjectId = destDb.MLeaderStyleDictionaryId
            Dim iMap As IdMapping = New IdMapping()
            ' Выбираем режим клонирования в зависимости от флага замены
            Dim mode As DuplicateRecordCloning

            If boolReplase = True Then
                ' Если стиль с таким именем уже есть — заменить его
                mode = DuplicateRecordCloning.Replace
            Else
                ' Если стиль с таким именем уже есть — оставить существующий (пропустить)
                mode = DuplicateRecordCloning.Ignore
            End If

            ' Клонируем найденный стиль(и) в словарь мультивыносок текущего чертежа
            ' MLeaderStyleCollection - что клонируем (коллекция ObjectId исходных стилей)
            ' destDictId - куда клонируем (словарь MLeaderStyle целевой БД)
            ' iMap - сюда вернётся карта соответствия "исходный Id -> новый Id"
            ' mode - как вести себя при совпадении имён (Replace / Ignore)
            ' False = не клонировать зависимости рекурсивно
            destDb.WblockCloneObjects(MLeaderStyleCollection, destDictId, iMap, mode, False)

            ' проверяем, что клон действительно создан/заменён
            Dim cloningSucceeded As Boolean = False
            For Each pair As IdPair In iMap
                ' Проверяем, что пара содержит валидные ID (клон создан)
                ' IsCloned в IdPair нет, но можно проверить, что клон не Null
                If Not pair.Value.IsNull Then
                    cloningSucceeded = True
                    Exit For
                End If
            Next

            If cloningSucceeded Then
                copyStyleMLeaderDestDraw = True
            Else
                ' Если при Ignore стиль уже существовал, клона не будет, 
                ' и это тоже может считаться успехом, если стиль уже есть.
                ' Но если вам нужно именно скопировать, то возвращайте False.
                copyStyleMLeaderDestDraw = False
            End If
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
            ' можно залогировать ex.ErrorStatus
            copyStyleMLeaderDestDraw = False
        Finally
            sourceDb.Dispose()
        End Try
    End Function

End Class
