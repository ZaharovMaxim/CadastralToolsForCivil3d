Imports Autodesk.AutoCAD.Runtime
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.ApplicationServices
Imports System.IO
Imports System.Text.RegularExpressions
Imports Autodesk.AutoCAD.Geometry
Imports Microsoft.Office.Interop.Excel
'\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
''' <summary>Общие параметры оформления кадастровых объектов и методы работы со слоями, типами линий и
''' текстовыми стилями AutoCAD.</summary>
Public Class StyleCadastralObject
    Private _color As Integer
    Private _layer As String
    Private _typeLine As String
    Private _scaleTypeLine As Double
    Private _weightLine As Double
    Private _db As Database = Nothing
    Private _templateXml As String
    Private _templateDwg As String
    ''' <summary>Задаёт начальное оформление для слоя 0. Тип линии Continuous, масштаб 1, цвет ACI 7 и вес
    ''' линии 0,20 мм.</summary>
    Public Sub New()
        _layer = "0"
        _typeLine = "Continuous"
        _color = 7
        _scaleTypeLine = 1
        _weightLine = 20
    End Sub

    ''' <summary>Индекс цвета AutoCAD. Значение 0 соответствует цвету по блоку, 256 — цвету по слою.</summary>
    Public Property Color As Integer
        Get
            Return _color
        End Get
        Set(value As Integer)
            _color = value
        End Set
    End Property

    ''' <summary>Имя слоя, на который помещается примитив при применении стиля.</summary>
    Public Property NameLayer As String
        Get
            Return _layer
        End Get
        Set(value As String)
            _layer = value
        End Set
    End Property

    ''' <summary>Имя типа линии в таблице типов линий чертежа.</summary>
    Public Property TypeLine As String
        Get
            Return _typeLine
        End Get
        Set(value As String)
            _typeLine = value
        End Set
    End Property

    ''' <summary>Коэффициент масштаба рисунка типа линии. По умолчанию равен 1.</summary>
    Public Property ScaleTypeLine As Double
        Get
            Return _scaleTypeLine
        End Get
        Set(value As Double)
            _scaleTypeLine = value
        End Set
    End Property

    ''' <summary>Вес линии в единицах перечисления AutoCAD LineWeight. Для числовой толщины 20 соответствует
    ''' 0,20 мм.</summary>
    Public Property WeightLine As Double
        Get
            Return _weightLine
        End Get
        Set(value As Double)
            _weightLine = value
        End Set
    End Property

    ''' <summary>База целевого чертежа для операций экземпляра. Её задают до создания или применения стиля.</summary>
    Public Property DBDrawing As Database
        Get
            Return _db
        End Get
        Set(value As Database)
            _db = value
        End Set
    End Property

    ''' <summary>Путь к XML-шаблону с описаниями слоёв, типов линий и текстовых стилей.</summary>
    Public Property TemplateXML As String
        Get
            Return _templateXml
        End Get
        Set(value As String)
            _templateXml = value
        End Set
    End Property

    ''' <summary>Путь к DWG-шаблону, из которого можно загрузить недостающие определения блоков и стили
    ''' мультивыносок.</summary>
    Public Property TemplateDWG As String
        Get
            Return _templateDwg
        End Get
        Set(value As String)
            _templateDwg = value
        End Set
    End Property
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'работа со слоями
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    ''' <summary>Находит слой в DBDrawing или создаёт его с указанными свойствами. Существующий слой сохраняет
    ''' своё оформление.</summary>
    ''' <param name="LayerStr">Имя слоя.</param>
    ''' <param name="color1">Индекс цвета ACI нового слоя.</param>
    ''' <param name="idlinetype">Идентификатор типа линии в целевом чертеже.</param>
    ''' <param name="wightline">Вес линии в единицах AutoCAD LineWeight.</param>
    ''' <returns>Идентификатор слоя либо ObjectId.Null, если база не задана или обработана ошибка AutoCAD.</returns>
    Public Function createLayer(ByVal LayerStr As String, Optional ByVal color1 As Short = Nothing, Optional ByVal idlinetype As ObjectId = Nothing, Optional ByVal wightline As Integer = Nothing) As ObjectId
        Dim idLayer As ObjectId = Nothing
        If IsNothing(DBDrawing) = False Then
            Using acTrans As Transaction = DBDrawing.TransactionManager.StartTransaction()
                Dim acLyrTbl As LayerTable
                acLyrTbl = acTrans.GetObject(DBDrawing.LayerTableId, OpenMode.ForRead)
                Try
                    If acLyrTbl.Has(LayerStr) = False Then
                        Dim acLyrTblRec As LayerTableRecord = New LayerTableRecord()
                        acLyrTblRec.Name = LayerStr 'имя слоя
                        'цвет слоя
                        If IsNothing(color1) = False Then
                            Dim color2 As Autodesk.AutoCAD.Colors.Color = Autodesk.AutoCAD.Colors.Color.FromColorIndex(Autodesk.AutoCAD.Colors.ColorMethod.ByAci, color1)
                            acLyrTblRec.Color = color2
                        End If
                        'тип линии
                        If IsNothing(idlinetype) = False Then
                            acLyrTblRec.LinetypeObjectId = idlinetype
                        End If
                        'вес линии
                        If IsNothing(wightline) = False Then
                            acLyrTblRec.LineWeight = wightline
                        End If
                        acLyrTbl.UpgradeOpen()
                        acLyrTbl.Add(acLyrTblRec)
                        acTrans.AddNewlyCreatedDBObject(acLyrTblRec, True)
                        acTrans.Commit()
                        Return acLyrTblRec.Id
                    Else
                        Return acLyrTbl.Item(LayerStr)
                    End If
                Catch ex As Autodesk.AutoCAD.Runtime.Exception
                End Try
            End Using
        End If
    End Function

    ''' <summary>Создаёт недостающий слой по параметрам шаблона. При необходимости ищет в TemplateXML описание
    ''' типа линии.</summary>
    ''' <param name="arrayProperties">В строке 0 расположены ключи Name, Color, LineType и LineWidth, в строке
    ''' 1 — их значения.</param>
    ''' <returns>Запись созданного слоя либо Nothing. При совпадении имени с существующим слоем метод также
    ''' может вернуть Nothing.</returns>
    ''' <remarks>Для последующего изменения слоя откройте его по ObjectId в своей транзакции.</remarks>
    Public Function createLayerRyArrayProperties(ByRef arrayProperties As String(,)) As LayerTableRecord
        Dim result As LayerTableRecord = Nothing
        If IsNothing(DBDrawing) = False Then
            If IsArray(arrayProperties) = True Then
                Dim nameLayer As String = "0"
                Dim colorLayer As Integer = 7
                Dim lineTypeLayer As String = "Continuous"
                Dim lineWightLayer As Integer = 20
                For i As Integer = 0 To arrayProperties.GetUpperBound(1)
                    Dim nameFields As String = arrayProperties(0, i)
                    Dim valFields As String = arrayProperties(1, i)
                    If IsNothing(nameFields) = True Then Continue For
                    nameFields = nameFields.Trim
                    If IsNothing(valFields) = True Then Continue For
                    valFields = valFields.Trim
                    If nameFields Like "Name" Then
                        nameLayer = valFields
                    ElseIf nameFields Like "Color" Then
                        colorLayer = Val(valFields)
                        If colorLayer < 0 Then colorLayer = 0
                        If colorLayer > 255 Then colorLayer = 7
                    ElseIf nameFields Like "LineType" Then
                        lineTypeLayer = valFields
                    ElseIf nameFields Like "LineWidth" Then
                        lineWightLayer = Val(valFields)
                    End If
                Next i
                If nameLayer.Trim.Length > 0 Then
                    'Start a transaction
                    Using tr As Transaction = DBDrawing.TransactionManager.StartTransaction()
                        Dim acLyrTbl As LayerTable = tr.GetObject(DBDrawing.LayerTableId, OpenMode.ForRead)
                        Try
                            If acLyrTbl.Has(nameLayer) = False Then
                                result = New LayerTableRecord()
                                result.Name = nameLayer 'имя слоя
                                'цвет слоя
                                Dim color2 As Autodesk.AutoCAD.Colors.Color = Autodesk.AutoCAD.Colors.Color.FromColorIndex(Autodesk.AutoCAD.Colors.ColorMethod.ByAci, colorLayer)
                                result.Color = color2
                                'тип линии
                                Dim acLineTypeTbl As LinetypeTable = tr.GetObject(DBDrawing.LinetypeTableId, OpenMode.ForRead)
                                If acLineTypeTbl.Has(lineTypeLayer) = True Then
                                    result.LinetypeObjectId = acLineTypeTbl.Item(lineTypeLayer)
                                Else
                                    'создаем тип линии из xml
                                    Dim arrayPropertiesLine As String(,) = {}
                                    Dim boolReadTypeLine As Boolean = CadastralTools.TemplateXML.FuncReadLineTypeInfoToXML(TemplateXML, lineTypeLayer, arrayPropertiesLine)
                                    If arrayPropertiesLine.Length > 0 Then
                                        Dim nameTypeLine As String = CadastralTools.MathFunction.findValueToArray2d(arrayPropertiesLine, "NameLineType")
                                        Dim deskTypeLine As String = CadastralTools.MathFunction.findValueToArray2d(arrayPropertiesLine, "DeskLineType")
                                        Dim codeTypeLine As String = CadastralTools.MathFunction.findValueToArray2d(arrayPropertiesLine, "CodeLineType")
                                        If IsNothing(nameTypeLine) = False And IsNothing(deskTypeLine) = False Then
                                            If nameTypeLine.Trim.Length > 0 And codeTypeLine.Trim.Length > 0 Then
                                                If IsNothing(deskTypeLine) = True Then deskTypeLine = nameTypeLine
                                                If deskTypeLine.Trim.Length = 0 Then deskTypeLine = nameTypeLine
                                                Dim recTypeline As LinetypeTableRecord = createTypeLineByCode(nameTypeLine, deskTypeLine, codeTypeLine)
                                                If IsNothing(recTypeline) = False Then
                                                    If recTypeline.Id.IsNull = False Then
                                                        result.LinetypeObjectId = recTypeline.Id
                                                    End If
                                                End If
                                            End If
                                        End If
                                    End If
                                End If
                                'вес линии
                                result.LineWeight = lineWightLayer
                                If acLyrTbl.IsWriteEnabled = False Then
                                    acLyrTbl.UpgradeOpen()
                                End If
                                acLyrTbl.Add(result)
                                tr.AddNewlyCreatedDBObject(result, True)
                            Else
                                Dim idLayer As ObjectId = acLyrTbl.Item(nameLayer)
                                If IsNothing(idLayer) = True Then
                                    If idLayer.IsNull = False Then
                                        result = idLayer.GetObject(OpenMode.ForWrite)
                                    End If
                                End If
                            End If
                        Catch ex As Autodesk.AutoCAD.Runtime.Exception
                            Return Nothing
                        End Try
                        tr.Commit()
                    End Using
                End If
            End If
        End If
        Return result
    End Function

    ''' <summary>Копирует определение слоя из DWG-шаблона в активный чертёж.</summary>
    ''' <param name="templateDWG">Путь к исходному DWG.</param>
    ''' <param name="NameLayer">Имя слоя в шаблоне.</param>
    ''' <param name="boolReplace">True заменяет одноимённый слой, False сохраняет существующее определение.</param>
    ''' <returns>True после выполнения копирования, в том числе при пропуске дубликата. False при отсутствии
    ''' слоя, активного документа или обработанной ошибке.</returns>
    Public Shared Function copyLayerDestDraw(ByVal templateDWG As String, ByVal NameLayer As String, Optional boolReplace As Boolean = False) As Boolean
        copyLayerDestDraw = False
        ' Используем Using для гарантированного освобождения ресурсов базы данных
        Using sourceDb As New Database(False, True)
            Try
                ' Читаем файл. Если произойдет ошибка, она будет перехвачена ниже.
                sourceDb.ReadDwgFile(templateDWG, FileShare.Read, True, String.Empty)
            Catch ex As Exception
                ' Здесь можно добавить логирование ошибки
                Return False
            End Try
            Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
            If acDoc Is Nothing Then
                Return False
            End If
            Dim destDb As Database = acDoc.Database
            Using sourceTr As Transaction = sourceDb.TransactionManager.StartTransaction()
                Try
                    Dim acLyrTbl As LayerTable = sourceTr.GetObject(sourceDb.LayerTableId, OpenMode.ForRead)
                    If acLyrTbl.Has(NameLayer) Then
                        Dim IDLayer As ObjectId = acLyrTbl.Item(NameLayer)
                        Dim ObjColID As New ObjectIdCollection()
                        ObjColID.Add(IDLayer)

                        Dim destDictId1 As ObjectId = destDb.LayerTableId
                        Dim iMap1 As New IdMapping()

                        If boolReplace Then
                            destDb.WblockCloneObjects(ObjColID, destDictId1, iMap1, DuplicateRecordCloning.Replace, False)
                        Else
                            destDb.WblockCloneObjects(ObjColID, destDictId1, iMap1, DuplicateRecordCloning.Ignore, False)
                        End If

                        sourceTr.Commit()
                        copyLayerDestDraw = True
                    Else
                        ' Слой не найден. Транзакция не коммитится, изменения не сохраняются.
                        Return False
                    End If
                Catch ex As Exception
                    ' При любой ошибке внутри транзакции она будет отменена (Abort) автоматически при выходе из Using.
                    ' sourceTr.Abort() не требуется, так как Using это сделает.
                    Return False
                End Try
            End Using
            ' Здесь sourceDb будет автоматически освобожден (Dispose) благодаря Using.
        End Using
    End Function

    ''' <summary>Перечисляет слои в порядке обхода таблицы слоёв чертежа.</summary>
    ''' <param name="db">База чертежа для чтения.</param>
    ''' <param name="firstNoneLayer">При True добавляет в начало списка пустую строку для выбора без указания
    ''' слоя.</param>
    ''' <returns>Список имён слоёв. При обработанной ошибке AutoCAD содержит уже прочитанные имена.</returns>
    Public Shared Function getAllLayersDWG(ByRef db As Database, Optional firstNoneLayer As Boolean = False) As List(Of String)
        Dim result As New List(Of String)
        If firstNoneLayer = True Then
            result.Add("")
        End If
        Try
            Using acTrans As Transaction = db.TransactionManager.StartTransaction()
                Dim acLyrTbl As LayerTable = acTrans.GetObject(db.LayerTableId, OpenMode.ForRead)
                For Each id As ObjectId In acLyrTbl
                    Dim acLyrTblRec As LayerTableRecord
                    acLyrTblRec = acTrans.GetObject(id, OpenMode.ForRead)
                    result.Add(acLyrTblRec.Name)
                Next
            End Using
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
        End Try
        Return result
    End Function
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'работа с типами линий
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    ''' <summary>Находит тип линии по имени или создаёт его по коду LIN. Разбирает штрихи, промежутки,
    ''' текстовые вставки и формы SHX.</summary>
    ''' <param name="nameTypeLine">Имя типа линии в DBDrawing.</param>
    ''' <param name="deskTypeLine">Описание типа линии для диспетчера типов линий.</param>
    ''' <param name="patternStr">Строка рисунка LIN, например A,0.5,-0.25. Числа задаются с десятичной точкой.</param>
    ''' <returns>Запись существующего или нового типа линии либо Nothing, если нет базы или строка не содержит
    ''' элементов рисунка.</returns>
    ''' <remarks>Для именованной формы метод ищет соответствующий файл SHP в папках поддержки AutoCAD. Поворот
    ''' вставки задаётся в градусах.</remarks>
    Public Function createTypeLineByCode(ByVal nameTypeLine As String, ByVal deskTypeLine As String, ByVal patternStr As String) As LinetypeTableRecord
        Dim result As LinetypeTableRecord = Nothing
        Dim patternLine As String() = patternStr.Split(",")
        Dim supportPatchFolder As String() = Nothing
        If patternStr.IndexOf("["c) >= 0 Then FuncFiles.FuncGetSupportFolderPath(supportPatchFolder)
        If IsArray(patternLine) = True Then
            If patternLine.Length > 1 Then
                Dim lenghtPattern As Double = 0
                Dim numDashes As Integer = 0
                For i As Integer = 0 To patternLine.Length - 1
                    Dim valZnStr As String = patternLine(i).Trim
                    Dim zn As Double
                    If Double.TryParse(valZnStr, Globalization.NumberStyles.Float, Globalization.CultureInfo.InvariantCulture, zn) Then
                        ' Точки (0) тоже занимают место в массиве штрихов.
                        lenghtPattern = lenghtPattern + Math.Abs(zn)
                        numDashes += 1
                    ElseIf Left(valZnStr, 1) Like "[[]" And numDashes = 0 Then
                        'сложный элемент в начале шаблона (без предшествующего штриха) занимает отдельный слот
                        numDashes += 1
                    End If
                Next i
                If IsNothing(DBDrawing) = False Then
                    Dim tr As Transaction = DBDrawing.TransactionManager.StartTransaction()
                    Using tr
                        Dim lt As LinetypeTable = CType(tr.GetObject(DBDrawing.LinetypeTableId, OpenMode.ForWrite), LinetypeTable)
                        Dim acTextStyleTbl As TextStyleTable = tr.GetObject(DBDrawing.TextStyleTableId, OpenMode.ForRead)
                        Dim idTextStyle As ObjectId = Nothing
                        If lt.Has(nameTypeLine) = True Then
                            Dim idTypeLine As ObjectId = lt.Item(nameTypeLine)
                            result = idTypeLine.GetObject(OpenMode.ForRead)
                        Else
                            Dim ltr As LinetypeTableRecord = New LinetypeTableRecord()
                            ltr.Name = nameTypeLine
                            ltr.AsciiDescription = deskTypeLine
                            ltr.NumDashes = numDashes
                            ltr.PatternLength = lenghtPattern
                            Dim index As Integer = 0

                            For i As Integer = 1 To patternLine.Length - 1
                                Dim tempstr As String = patternLine(i).Trim
                                Dim dash As Double
                                If Double.TryParse(tempstr, Globalization.NumberStyles.Float, Globalization.CultureInfo.InvariantCulture, dash) Then
                                    ltr.SetDashLengthAt(index, dash)
                                    index += 1
                                Else
                                    '==================================================================
                                    'сложный тип линии
                                    If Left(tempstr, 1) Like "[[]" Then
                                        tempstr = Mid(tempstr, 2)
                                        tempstr = tempstr.Replace("""", "")
                                        Dim indexForm As Integer = 0
                                        Dim namefile As String = ""
                                        Dim S As Double = 1
                                        Dim R As Double = 0
                                        Dim X As Double = 0
                                        Dim Y As Double = 0
                                        If index > 0 Then
                                            index -= 1
                                        End If

                                        For j As Integer = i + 1 To patternLine.Length - 1
                                            Dim tempStr2 As String = patternLine(j).Trim
                                            Dim boolEnd As Boolean = False
                                            If Right(tempStr2, 1) Like "[]]" Then
                                                boolEnd = True
                                                tempStr2 = Mid(tempStr2, 1, tempStr2.Length - 1)
                                            End If
                                            If Left(tempStr2, 2) Like "S=" Or Left(tempStr2, 2) Like "s=" Then
                                                S = Val(Mid(tempStr2, 3))
                                            ElseIf Left(tempStr2, 2) Like "R=" Or Left(tempStr2, 2) Like "r=" Then
                                                R = Val(Mid(tempStr2, 3))
                                            ElseIf Left(tempStr2, 2) Like "U=" Or Left(tempStr2, 2) Like "u=" Then
                                                R = Val(Mid(tempStr2, 3))
                                            ElseIf Left(tempStr2, 2) Like "X=" Or Left(tempStr2, 2) Like "x=" Then
                                                X = Val(Mid(tempStr2, 3))
                                            ElseIf Left(tempStr2, 2) Like "Y=" Or Left(tempStr2, 2) Like "y=" Then
                                                Y = Val(Mid(tempStr2, 3))
                                            Else
                                                namefile = tempStr2
                                                If Right(namefile, 4) Like ".shx" Then
                                                    For Each id As ObjectId In acTextStyleTbl
                                                        Dim recTextStyle As TextStyleTableRecord = id.GetObject(OpenMode.ForRead)
                                                        If recTextStyle.FileName Like namefile Then
                                                            idTextStyle = id
                                                            Exit For
                                                        End If
                                                    Next
                                                    If IsNothing(idTextStyle) = True OrElse idTextStyle.IsNull = True Then
                                                        idTextStyle = createTextStyle("", namefile, False)
                                                    End If
                                                    Dim FindFile As String = namefile.Replace("shx", "shp")
                                                    If IsArray(supportPatchFolder) = True Then
                                                        For k As Integer = 0 To supportPatchFolder.Length - 1
                                                            Dim namefiletemp As String = supportPatchFolder(k) & "\" & FindFile
                                                            If File.Exists(namefiletemp) = True Then
                                                                'ищем индекс формы
                                                                Dim inputshp As StreamReader = New StreamReader(namefiletemp, True)
                                                                Dim line2 As String
                                                                Dim regMatch As String = "\*"
                                                                Do Until inputshp.EndOfStream
                                                                    line2 = inputshp.ReadLine().Trim 'считываем строку
                                                                    If line2.Length > 0 Then
                                                                        Dim flagread As String = Left(line2, 1)
                                                                        If Regex.IsMatch(flagread, regMatch) Then 'chr(*)
                                                                            Dim arrayShp As String() = line2.Split(",")
                                                                            If IsArray(arrayShp) = True Then
                                                                                If arrayShp.GetUpperBound(0) > 1 Then
                                                                                    If arrayShp(2).Trim Like tempstr Then
                                                                                        Dim StrNumb As String = arrayShp(0).Trim
                                                                                        If StrNumb.Length > 1 Then
                                                                                            Dim Numbshp As Integer = Val(Mid(StrNumb, 2))
                                                                                            If Numbshp > 0 Then
                                                                                                indexForm = Numbshp
                                                                                                Exit Do
                                                                                            End If
                                                                                        End If
                                                                                    End If
                                                                                End If
                                                                            End If
                                                                        End If
                                                                    End If
                                                                Loop
                                                                inputshp.Close()
                                                            End If
                                                        Next k
                                                    End If
                                                Else
                                                    'ищем текстовый стиль
                                                    If acTextStyleTbl.Has(namefile) = True Then
                                                        idTextStyle = acTextStyleTbl.Item(namefile)
                                                    Else
                                                        idTextStyle = createTextStyle(namefile, "", False)
                                                    End If
                                                End If
                                            End If
                                            If boolEnd = True Then
                                                i = j
                                                Exit For
                                            End If
                                        Next j
                                        If indexForm > 0 Then
                                            ltr.SetShapeNumberAt(index, indexForm)
                                        Else
                                            ltr.SetTextAt(index, tempstr)
                                        End If
                                        ltr.SetShapeStyleAt(index, idTextStyle)
                                        ltr.SetShapeScaleAt(index, Val(S))
                                        'API ожидает радианы, в шаблонах углы в градусах (R= и U=)
                                        ltr.SetShapeRotationAt(index, Val(R) * Math.PI / 180)
                                        ltr.SetShapeOffsetAt(index, New Vector2d(X, Y))
                                        index += 1
                                        idTextStyle = Nothing
                                    End If
                                End If
                            Next i
                            Dim ltId As ObjectId = lt.Add(ltr)
                            tr.AddNewlyCreatedDBObject(ltr, True)
                            result = ltr
                        End If
                        tr.Commit()
                    End Using
                End If
            End If
        End If
        Return result
    End Function

    ''' <summary>Загружает тип линии из DWG-шаблона в таблицу типов линий активного чертежа.</summary>
    ''' <param name="templateDWG">Путь к файлу шаблона.</param>
    ''' <param name="NameTypeLine">Имя типа линии в исходном чертеже.</param>
    ''' <param name="boolReplase">True заменяет одноимённое определение, False пропускает дубликат.</param>
    ''' <returns>True после операции копирования. False при отсутствии файла, активного документа, типа линии
    ''' или при обработанной ошибке.</returns>
    Public Shared Function copyTypeLineDestDraw(ByVal templateDWG As String, ByVal NameTypeLine As String, Optional boolReplase As Boolean = False) As Boolean
        copyTypeLineDestDraw = False

        If String.IsNullOrEmpty(templateDWG) OrElse String.IsNullOrEmpty(NameTypeLine) Then
            Return False
        End If

        If Not System.IO.File.Exists(templateDWG) Then
            Return False
        End If

        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        If acDoc Is Nothing Then
            Return False
        End If
        Dim destDb As Database = acDoc.Database

        Try
            Using sourceDb As New Database(False, True)
                sourceDb.ReadDwgFile(templateDWG, System.IO.FileShare.Read, True, String.Empty)

                Using sourceTr As Transaction = sourceDb.TransactionManager.StartTransaction()
                    Dim acLineTypTbl As LinetypeTable =
                    TryCast(sourceTr.GetObject(sourceDb.LinetypeTableId, OpenMode.ForRead), LinetypeTable)

                    If acLineTypTbl Is Nothing OrElse Not acLineTypTbl.Has(NameTypeLine) Then
                        sourceTr.Abort()
                        Return False
                    End If

                    Dim IDTypeLine As ObjectId = acLineTypTbl.Item(NameTypeLine)
                    Dim ObjColID As New ObjectIdCollection()
                    ObjColID.Add(IDTypeLine)

                    Dim iMap As New IdMapping()
                    Dim cloneMode As DuplicateRecordCloning =
                    If(boolReplase, DuplicateRecordCloning.Replace, DuplicateRecordCloning.Ignore)

                    destDb.WblockCloneObjects(ObjColID, destDb.LinetypeTableId, iMap, cloneMode, False)

                    sourceTr.Commit()
                End Using
            End Using

            copyTypeLineDestDraw = True
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
            ' Логирование при необходимости
            copyTypeLineDestDraw = False
        Catch ex As System.Exception
            ' Логирование при необходимости
            copyTypeLineDestDraw = False
        End Try

        Return copyTypeLineDestDraw
    End Function
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'стиль текста
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    ''' <summary>Предназначен для поиска или создания именованного текстового стиля либо записи файла форм SHX.</summary>
    ''' <param name="NameTextStyle">Имя стиля. Пустая строка выбирает режим работы с файлом форм.</param>
    ''' <param name="NameFont">Имя шрифта для текстового стиля или имя файла SHX для форм.</param>
    ''' <param name="NameItalic">Признак курсива для нового именованного стиля.</param>
    ''' <returns>В текущей реализации при заданной DBDrawing возвращает ObjectId.Null.</returns>
    ''' <remarks>Проверка IsNothing(DBDrawing) пропускает создание при заданной базе. Если база не задана,
    ''' обращение к TransactionManager вызывает исключение.</remarks>
    Public Function createTextStyle(ByVal NameTextStyle As String, ByVal NameFont As String, ByVal NameItalic As Boolean) As ObjectId
        Dim result As ObjectId = Nothing
        If IsNothing(DBDrawing) Then
            Dim tr As Transaction = DBDrawing.TransactionManager.StartTransaction()
            Try
                Using tr
                    Dim StText As TextStyleTable = tr.GetObject(DBDrawing.TextStyleTableId, OpenMode.ForWrite)
                    If NameTextStyle.Trim.Length > 0 Then
                        If StText.Has(NameTextStyle) = True Then
                            Dim idTextStyle As ObjectId = StText.Item(NameTextStyle)
                            result = idTextStyle
                        Else
                            Dim TextStyleLine As TextStyleTableRecord = New TextStyleTableRecord()
                            TextStyleLine.Name = NameTextStyle
                            Dim acFont As Autodesk.AutoCAD.GraphicsInterface.FontDescriptor = TextStyleLine.Font
                            Dim acNewFont As Autodesk.AutoCAD.GraphicsInterface.FontDescriptor
                            If NameFont.Trim.Length = 0 Then
                                For Each fontFamily As System.Windows.Media.FontFamily In System.Windows.Media.Fonts.SystemFontFamilies
                                    If fontFamily.Source Like "Arial" Then
                                        NameFont = fontFamily.Source
                                        Exit For
                                    End If
                                    NameFont = fontFamily.Source
                                Next
                            End If
                            If NameItalic = True Then
                                acNewFont = New Autodesk.AutoCAD.GraphicsInterface.FontDescriptor(NameFont, acFont.Bold = True, acFont.Italic = True, acFont.CharacterSet, acFont.PitchAndFamily)
                            Else
                                acNewFont = New Autodesk.AutoCAD.GraphicsInterface.FontDescriptor(NameFont, acFont.Bold = True, acFont.Italic = False, acFont.CharacterSet, acFont.PitchAndFamily)
                            End If
                            TextStyleLine.Font = acNewFont
                            Dim idTextStyle As ObjectId = StText.Add(TextStyleLine)
                            tr.AddNewlyCreatedDBObject(TextStyleLine, True)
                            result = idTextStyle
                        End If
                    Else
                        Dim idTextStyle As ObjectId = GetObjectIdOfTextStyleWithFileName(StText, NameFont)
                        If idTextStyle.IsNull Then
                            Dim tstr As TextStyleTableRecord = New TextStyleTableRecord()
                            tstr.IsShapeFile = True
                            tstr.FileName = NameFont
                            idTextStyle = StText.Add(tstr)
                            tr.AddNewlyCreatedDBObject(tstr, True)
                        End If
                        result = idTextStyle
                    End If
                    tr.Commit()
                End Using
            Catch ex As System.Exception
            End Try
        End If
        Return result
    End Function

    ''' <summary>Находит текстовый стиль по имени либо создаёт его по параметрам шаблона. Существующий стиль
    ''' сохраняет свои настройки.</summary>
    ''' <param name="DBDrawing">База чертежа, в которой ищется или создаётся стиль.</param>
    ''' <param name="arrayProperties">Строка 0 содержит имена полей, строка 1 — значения NameTextStyle,
    ''' NameFont, Italic, TextStyleHeight, TextStyleRotate и TextStylePrior.</param>
    ''' <returns>Идентификатор стиля или ObjectId.Null, если получить стиль не удалось.</returns>
    ''' <remarks>По умолчанию используется имя CADASTRAL_OBJECT. TextStyleRotate задаёт угол наклона символов.
    ''' Поле Annotative считывается, но не применяется.</remarks>
    Public Shared Function createTextStyleByArrayProperties(ByRef DBDrawing As Database, ByRef arrayProperties As String(,)) As ObjectId
        Dim result As ObjectId = Nothing
        If IsNothing(DBDrawing) = False Then
            If IsArray(arrayProperties) = True Then
                Dim nameTextStyle As String = "CADASTRAL_OBJECT"
                Dim nameFont As String = "arial.ttf"
                Dim NameItalic As Boolean = False
                Dim anno As Boolean = False
                Dim TextStyleHeight As Double = 0
                Dim TextStyleRotate As Double = 0
                Dim TextStylePrior As Double = 2.5
                For i As Integer = 0 To arrayProperties.GetUpperBound(1)
                    Dim nameFields As String = arrayProperties(0, i)
                    Dim valFields As String = arrayProperties(1, i)
                    If IsNothing(nameFields) = True Then Continue For
                    nameFields = nameFields.Trim
                    If IsNothing(valFields) = True Then Continue For
                    valFields = valFields.Trim
                    If nameFields Like "NameTextStyle" Then
                        nameTextStyle = valFields
                    ElseIf nameFields Like "NameFont" Then
                        nameFont = valFields
                    ElseIf nameFields Like "Italic" Then
                        NameItalic = CBool(valFields)
                    ElseIf nameFields Like "Annotative" Then
                        anno = CBool(valFields)
                    ElseIf nameFields Like "TextStyleHeight" Then
                        TextStyleHeight = Val(valFields)
                    ElseIf nameFields Like "TextStyleRotate" Then
                        TextStyleRotate = Val(valFields)
                    ElseIf nameFields Like "TextStylePrior" Then
                        TextStylePrior = Val(valFields)
                    End If
                Next i
                If nameTextStyle.Trim.Length > 0 Then
                    'Start a transaction
                    Using tr As Transaction = DBDrawing.TransactionManager.StartTransaction()
                        Dim StText As TextStyleTable = tr.GetObject(DBDrawing.TextStyleTableId, OpenMode.ForWrite)
                        Try
                            If StText.Has(nameTextStyle) = False Then
                                Dim TextStyleLine As TextStyleTableRecord = New TextStyleTableRecord()
                                TextStyleLine.Name = nameTextStyle
                                Dim acFont As Autodesk.AutoCAD.GraphicsInterface.FontDescriptor = TextStyleLine.Font
                                Dim acNewFont As Autodesk.AutoCAD.GraphicsInterface.FontDescriptor
                                If nameFont.Trim.Length = 0 Then
                                    For Each fontFamily As System.Windows.Media.FontFamily In System.Windows.Media.Fonts.SystemFontFamilies
                                        If fontFamily.Source Like "Arial" Then
                                            nameFont = fontFamily.Source
                                            Exit For
                                        End If
                                        nameFont = fontFamily.Source
                                    Next
                                End If
                                If NameItalic = True Then
                                    acNewFont = New Autodesk.AutoCAD.GraphicsInterface.FontDescriptor(nameFont, acFont.Bold = True, acFont.Italic = True, acFont.CharacterSet, acFont.PitchAndFamily)
                                Else
                                    acNewFont = New Autodesk.AutoCAD.GraphicsInterface.FontDescriptor(nameFont, acFont.Bold = True, acFont.Italic = False, acFont.CharacterSet, acFont.PitchAndFamily)
                                End If
                                TextStyleLine.Font = acNewFont
                                TextStyleLine.TextSize = TextStyleHeight
                                TextStyleLine.ObliquingAngle = TextStyleRotate
                                TextStyleLine.PriorSize = TextStylePrior
                                Dim idTextStyle As ObjectId = StText.Add(TextStyleLine)
                                tr.AddNewlyCreatedDBObject(TextStyleLine, True)
                                result = idTextStyle
                            Else
                                Dim idTextStyle As ObjectId = StText.Item(nameTextStyle)
                                If IsNothing(idTextStyle) = False Then
                                    If idTextStyle.IsNull = False Then
                                        result = idTextStyle
                                    End If
                                End If
                            End If
                        Catch ex As Autodesk.AutoCAD.Runtime.Exception
                            Return Nothing
                        End Try
                        tr.Commit()
                    End Using
                End If
            End If
        End If
        Return result
    End Function

    ''' <summary>Читает непустые имена текстовых стилей из таблицы чертежа.</summary>
    ''' <param name="db">База чертежа для чтения.</param>
    ''' <returns>Список имён в порядке обхода таблицы. Если чтение прервано, возвращает уже собранные имена.</returns>
    Public Shared Function getAllTextStyleDwg(ByRef db As Database) As List(Of String)
        Dim result As New List(Of String)
        Try
            Using acTrans As Transaction = db.TransactionManager.StartTransaction()
                Dim acTextStyleTbl As TextStyleTable = acTrans.GetObject(db.TextStyleTableId, OpenMode.ForRead)
                For Each id As ObjectId In acTextStyleTbl
                    Dim acTextStyleRec As TextStyleTableRecord = acTrans.GetObject(id, OpenMode.ForRead)
                    If acTextStyleRec.Name.Trim.Length > 0 Then
                        result.Add(acTextStyleRec.Name)
                    End If
                Next
            End Using
        Catch
        End Try
        Return result
    End Function

    ''' <summary>Ищет текстовый стиль в таблице чертежа по имени.</summary>
    ''' <param name="db">База чертежа для поиска.</param>
    ''' <param name="NameTextStyle">Искомое имя. Сравнение выполняется оператором VB Like после удаления
    ''' пробелов по краям имени из таблицы.</param>
    ''' <returns>Идентификатор первого совпадения либо ObjectId.Null, если стиль не найден или произошла
    ''' ошибка.</returns>
    Public Shared Function getIDTextStyleByName(ByRef db As Database, ByVal NameTextStyle As String) As ObjectId
        Dim result As ObjectId = Nothing
        Try
            Using acTrans As Transaction = db.TransactionManager.StartTransaction()
                Dim acTextStyleTbl As TextStyleTable = acTrans.GetObject(db.TextStyleTableId, OpenMode.ForRead)
                For Each id As ObjectId In acTextStyleTbl
                    Dim acTextStyleRec As TextStyleTableRecord = acTrans.GetObject(id, OpenMode.ForRead)
                    Dim NameStyle As String = acTextStyleRec.Name.Trim
                    If NameTextStyle Like NameStyle Then
                        result = acTextStyleRec.Id
                        Return result
                    End If
                Next
            End Using
        Catch ex As System.Exception
            Exit Function
        End Try
        Return result
    End Function

    ''' <summary>Ищет запись файла форм SHX в таблице текстовых стилей, сопоставляя пути к файлам без учёта
    ''' регистра.</summary>
    ''' <param name="tst">Таблица текстовых стилей из DBDrawing, открытая для чтения.</param>
    ''' <param name="shxFileName">Имя или путь к файлу SHX, который AutoCAD может найти в папках поиска
    ''' шрифтов.</param>
    ''' <returns>Идентификатор найденной записи с признаком IsShapeFile либо ObjectId.Null, если совпадений нет
    ''' или поиск прерван.</returns>
    Public Function GetObjectIdOfTextStyleWithFileName(ByVal tst As TextStyleTable, ByVal shxFileName As String) As ObjectId
        Dim result As ObjectId = Nothing
        Try
            Using Tr As Transaction = DBDrawing.TransactionManager.StartTransaction()
                Dim FullShxFileName As String = HostApplicationServices.Current.FindFile(shxFileName, tst.Database, FindFileHint.FontFile).ToLower()
                For Each idtsr As ObjectId In tst
                    Dim tstr As TextStyleTableRecord = TryCast(Tr.GetObject(idtsr, OpenMode.ForRead), TextStyleTableRecord)
                    If Not tstr.IsShapeFile Then Continue For
                    Dim filename As String = tstr.FileName.ToLower()
                    Try
                        filename = HostApplicationServices.Current.FindFile(filename, tst.Database, FindFileHint.FontFile).ToLower()
                    Catch
                    End Try
                    If FullShxFileName = filename Then
                        result = tstr.ObjectId
                    End If
                Next
            End Using
        Catch ex As System.Exception
        End Try
        Return result
    End Function

End Class
