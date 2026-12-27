Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.Geometry

''' <summary>Хранит параметры атрибута и выполняет чтение, размещение и запись атрибутов блока.</summary>
Public Class StyleCadastralAttributeBlock
    Private _nameField As String
    Private _valueField As String
    Private _definition As String
    Private _rotation As Double
    Private _height As Double
    Private _X As Double
    Private _Y As Double
    Private _alignmentH As Integer
    Private _alignmentY As Integer
    Private _visible As Boolean
    Private _textStyle As String
    Private _color As Integer
    ''' <summary>Задаёт пустые строки, высоту текста 2, цвет ACI 7, видимость и нулевые значения координат,
    ''' угла и выравнивания.</summary>
    Public Sub New()
        _nameField = ""
        _valueField = ""
        _definition = ""
        _rotation = 0
        _height = 2
        _X = 0
        _Y = 0
        _alignmentH = 0
        _alignmentY = 0
        _visible = True
        _textStyle = ""
        _color = 7
    End Sub

    ''' <summary>Тег атрибута, по которому выполняется сопоставление с атрибутами вставки.</summary>
    Public Property TagAttribute As String
        Get
            Return _nameField
        End Get
        Set(value As String)
            _nameField = value
        End Set
    End Property

    ''' <summary>Текстовое значение атрибута. В setAttributesStyle это поле в конце чтения получает имя
    ''' текстового стиля.</summary>
    Public Property TextStringAttribute As String
        Get
            Return _valueField
        End Get
        Set(value As String)
            _valueField = value
        End Set
    End Property

    ''' <summary>Текст приглашения Prompt из определения атрибута блока.</summary>
    Public Property DefinitionAttribute As String
        Get
            Return _definition
        End Get
        Set(value As String)
            _definition = value
        End Set
    End Property

    ''' <summary>Угол в радианах. При чтении берётся поворот Rotation, а при записи через
    ''' writeAttributesInBlockReference значение используется для наклона Oblique.</summary>
    Public Property RotationAttribute As Double
        Get
            Return _rotation
        End Get
        Set(value As Double)
            _rotation = value
        End Set
    End Property

    ''' <summary>Высота текста атрибута в единицах чертежа.</summary>
    Public Property HeightAttribute As Double
        Get
            Return _height
        End Get
        Set(value As Double)
            _height = value
        End Set
    End Property

    ''' <summary>Координата X точки вставки атрибута. После calculatePositionAttributes содержит относительное
    ''' смещение по X.</summary>
    Public Property XAttribute As Double
        Get
            Return _X
        End Get
        Set(value As Double)
            _X = value
        End Set
    End Property

    ''' <summary>Координата Y точки вставки атрибута. После calculatePositionAttributes содержит относительное
    ''' смещение по Y.</summary>
    Public Property YAttribute As Double
        Get
            Return _Y
        End Get
        Set(value As Double)
            _Y = value
        End Set
    End Property

    ''' <summary>Код горизонтального выравнивания текста атрибута.</summary>
    Public Property HorizontalAlignment As Integer
        Get
            Return _alignmentH
        End Get
        Set(value As Integer)
            _alignmentH = value
        End Set
    End Property

    ''' <summary>Код вертикального выравнивания текста атрибута.</summary>
    Public Property VerticalAlignment As Integer
        Get
            Return _alignmentY
        End Get
        Set(value As Integer)
            _alignmentY = value
        End Set
    End Property

    ''' <summary>Признак видимости атрибута во вставке блока.</summary>
    Public Property VisibleAttribute As Boolean
        Get
            Return _visible
        End Get
        Set(value As Boolean)
            _visible = value
        End Set
    End Property

    ''' <summary>Имя текстового стиля атрибута в целевом чертеже.</summary>
    Public Property TextStyleAttribute As String
        Get
            Return _textStyle
        End Get
        Set(value As String)
            _textStyle = value
        End Set
    End Property

    ''' <summary>Индекс цвета атрибута. При записи принимаются значения от 0 до 256.</summary>
    Public Property ColorAttribute As Integer
        Get
            Return _color
        End Get
        Set(value As Integer)
            _color = value
        End Set
    End Property
    '===================================================================================
    ''' <summary>Перебирает атрибуты вставки, считывает их оформление и ищет в определении блока приглашение по
    ''' тегу.</summary>
    ''' <param name="db">База чертежа, содержащая вставку и определение блока.</param>
    ''' <param name="blkPoint">Вставка, из которой читаются атрибуты.</param>
    ''' <returns>False при отсутствии базы или вставки либо при ошибке чтения. True после обхода, в том числе
    ''' для пустой коллекции.</returns>
    ''' <remarks>Каждый атрибут перезаписывает свойства этого экземпляра. В TextStringAttribute после чтения
    ''' текста записывается имя стиля. Для получения всех значений используйте readArrtibutes.</remarks>
    Public Function setAttributesStyle(ByRef db As Database, ByVal blkPoint As BlockReference) As Boolean
        setAttributesStyle = False
        If IsNothing(db) = True Then
            Return False
        End If
        If IsNothing(blkPoint) = True Then
            Return False
        End If
        Using acTrans As Transaction = db.TransactionManager.StartTransaction()
            Try
                Dim bt As BlockTable = acTrans.GetObject(db.BlockTableId, OpenMode.ForRead)
                Dim btr As BlockTableRecord = CType(acTrans.GetObject(bt(blkPoint.Name), OpenMode.ForRead), BlockTableRecord)
                Dim attCol As AttributeCollection = blkPoint.AttributeCollection
                For Each attId As ObjectId In attCol
                    Dim attRef As AttributeReference = acTrans.GetObject(attId, OpenMode.ForRead)
                    TagAttribute = attRef.Tag 'имя поля
                    TextStringAttribute = attRef.TextString 'значение
                    HeightAttribute = attRef.Height 'высота атрибута
                    RotationAttribute = attRef.Rotation 'угол атрибута
                    TextStringAttribute = attRef.TextStyleName 'стиль текста
                    ColorAttribute = attRef.ColorIndex 'цвет
                    XAttribute = attRef.Position.X
                    YAttribute = attRef.Position.Y
                    VisibleAttribute = attRef.Visible
                    If btr.HasAttributeDefinitions Then
                        For Each ObjId As ObjectId In btr
                            Dim obj As Autodesk.AutoCAD.DatabaseServices.Entity = acTrans.GetObject(ObjId, OpenMode.ForRead)
                            If TypeOf obj Is AttributeDefinition Then
                                Dim AttDef As AttributeDefinition = obj
                                Dim TAG_string As String = AttDef.Tag
                                Dim PROMPT_String As String = AttDef.Prompt
                                If TAG_string Like attRef.Tag Then
                                    DefinitionAttribute = PROMPT_String 'описание поля
                                    Exit For
                                End If
                            End If
                        Next
                    End If
                Next
            Catch
                Exit Function
            End Try
            Return True
        End Using
    End Function
    '-===================================================================================
    ''' <summary>Считывает теги и текстовые значения атрибутов одной вставки блока.</summary>
    ''' <param name="db">База чертежа для чтения.</param>
    ''' <param name="userBlock">Вставка блока с коллекцией атрибутов.</param>
    ''' <returns>Словарь с тегами в качестве ключей. При повторном теге сохраняется первое значение. Если
    ''' данных нет, словарь пуст. При исключении во время обхода возвращается Nothing.</returns>
    Public Shared Function readArrtibutes(ByRef db As Database, ByVal userBlock As BlockReference) As Dictionary(Of String, String)
        Dim result As New Dictionary(Of String, String)
        If IsNothing(db) = False Then
            If IsNothing(userBlock) = False Then
                If userBlock.AttributeCollection.Count > 0 Then
                    Using acTrans As Transaction = db.TransactionManager.StartTransaction()
                        Try
                            Dim attCol As AttributeCollection = userBlock.AttributeCollection
                            For Each attId As ObjectId In attCol
                                Dim attRef As AttributeReference = acTrans.GetObject(attId, OpenMode.ForRead)
                                If result.ContainsKey(attRef.Tag) = False Then
                                    result.Add(attRef.Tag, attRef.TextString)
                                End If
                            Next
                        Catch
                            Exit Function
                        End Try
                    End Using
                End If
            End If
        End If
        Return result
    End Function
    '-===================================================================================
    ''' <summary>Возвращает текст первого атрибута, тег которого соответствует условию поиска.</summary>
    ''' <param name="db">База чертежа для чтения.</param>
    ''' <param name="userBlock">Вставка блока, в которой выполняется поиск.</param>
    ''' <param name="tagAttribute">Тег или шаблон сравнения VB Like.</param>
    ''' <returns>Найденное значение либо пустая строка при отсутствии совпадения, неполных входных данных или
    ''' обработанной ошибке.</returns>
    Public Shared Function readTextStringByAttribute(ByRef db As Database, ByVal userBlock As BlockReference, ByVal tagAttribute As String) As String
        readTextStringByAttribute = ""
        If IsNothing(db) = False Then
            If IsNothing(userBlock) = False Then
                If IsNothing(tagAttribute) = False Then
                    Using acTrans As Transaction = db.TransactionManager.StartTransaction()
                        Try
                            Dim attCol As AttributeCollection = userBlock.AttributeCollection
                            If attCol.Count > 0 Then
                                For Each attId As ObjectId In attCol
                                    Dim attRef As AttributeReference = acTrans.GetObject(attId, OpenMode.ForRead)
                                    If attRef.Tag Like tagAttribute Then
                                        readTextStringByAttribute = attRef.TextString
                                        Exit Function
                                    End If
                                Next
                            End If
                        Catch
                            Exit Function
                        End Try
                    End Using
                End If
            End If
        End If
    End Function
    '-===================================================================================
    ''' <summary>Обновляет текст существующих атрибутов по тегам без учёта регистра. Новые атрибуты не создаёт.</summary>
    ''' <param name="db">База чертежа, содержащая вставку.</param>
    ''' <param name="userBlock">Вставка, атрибуты которой требуется изменить.</param>
    ''' <param name="dictAttributes">Словарь, где ключом служит тег, а значением — новый текст.</param>
    ''' <returns>False при неполных данных, пустом словаре или ошибке общего обхода. True после подтверждения
    ''' транзакции, даже если совпадений нет.</returns>
    ''' <remarks>Ошибки отдельных атрибутов пропускаются. Положение и оформление атрибутов сохраняются.</remarks>
    Public Shared Function UpdateAttributesInBlockReference(ByRef db As Database, ByRef userBlock As BlockReference, ByVal dictAttributes As Dictionary(Of String, String)) As Boolean
        UpdateAttributesInBlockReference = False
        If IsNothing(db) = True Then
            Return False
        End If
        If IsNothing(userBlock) = True Then
            Return False
        End If
        If IsNothing(dictAttributes) = True Then
            Return False
        End If
        If dictAttributes.Count = 0 Then
            Return False
        End If
        Using acTrans As Transaction = db.TransactionManager.StartTransaction()
            Try
                Dim acTextStyleTbl As TextStyleTable = acTrans.GetObject(db.TextStyleTableId, OpenMode.ForRead)
                Dim attCol As AttributeCollection = userBlock.AttributeCollection
                For Each attId As ObjectId In attCol
                    Try
                        Dim attRef As AttributeReference = acTrans.GetObject(attId, OpenMode.ForWrite)
                        Dim atributeTag As String = attRef.Tag
                        'поиск ключа без учета регистра
                        Dim foundKey As String = Nothing
                        For Each keyAttribute As String In dictAttributes.Keys
                            If String.Equals(keyAttribute, atributeTag, StringComparison.OrdinalIgnoreCase) Then
                                foundKey = keyAttribute
                                Exit For
                            End If
                        Next
                        If IsNothing(foundKey) = False Then
                            Dim newValue As String = dictAttributes.Item(foundKey)
                            attRef.TextString = newValue
                        End If
                    Catch ex As System.Exception
                    End Try
                Next
            Catch
                Exit Function
            End Try
            acTrans.Commit()
        End Using
        Return True
    End Function
    '-===================================================================================
    ''' <summary>Сопоставляет атрибуты вставки с элементами списка по тегу и записывает параметры совпавших
    ''' атрибутов.</summary>
    ''' <param name="db">База чертежа со вставкой и таблицей текстовых стилей.</param>
    ''' <param name="userBlock">Вставка блока, существующие атрибуты которой открываются для записи.</param>
    ''' <param name="listAttributes">Параметры видимости, высоты, наклона, стиля, цвета и положения атрибутов.</param>
    ''' <returns>True устанавливается при выполнении Commit внутри цикла по атрибутам. Результат не
    ''' подтверждает запись всего списка.</returns>
    ''' <remarks>В TextString записывается TagAttribute, а в Oblique — RotationAttribute. Для видимых атрибутов
    ''' задаётся позиция (XAttribute, YAttribute, 0). Для замены только текста используйте
    ''' UpdateAttributesInBlockReference.</remarks>
    Public Shared Function writeAttributesInBlockReference(ByRef db As Database, ByRef userBlock As BlockReference, ByVal listAttributes As List(Of StyleCadastralAttributeBlock)) As Boolean
        writeAttributesInBlockReference = False
        If IsNothing(db) = True Then
            Return False
        End If
        If IsNothing(userBlock) = True Then
            Return False
        End If
        If IsNothing(listAttributes) = True Then
            Return False
        End If
        If listAttributes.Count = 0 Then
            Return False
        End If
        Using acTrans As Transaction = db.TransactionManager.StartTransaction()
            Try
                Dim acTextStyleTbl As TextStyleTable = acTrans.GetObject(db.TextStyleTableId, OpenMode.ForRead)
                Dim attCol As AttributeCollection = userBlock.AttributeCollection
                For Each attId As ObjectId In attCol
                    Try
                        Dim attRef As AttributeReference = acTrans.GetObject(attId, OpenMode.ForWrite)
                        Dim atributeTag As String = attRef.Tag
                        For i As Integer = 0 To listAttributes.Count - 1
                            Dim userAttribute As StyleCadastralAttributeBlock = listAttributes(i)
                            If userAttribute.TagAttribute Like atributeTag Then
                                Dim valField As String = userAttribute.TagAttribute
                                If valField.Trim.Length > 0 Then
                                    'значение атрибута
                                    attRef.TextString = valField
                                    'видимость атрибута
                                    attRef.Visible = userAttribute.VisibleAttribute
                                    If attRef.Visible = True Then
                                        'высота
                                        Dim heightAttr As Double = userAttribute.HeightAttribute
                                        If heightAttr > 0 Then
                                            attRef.Height = heightAttr
                                        End If
                                        'угол
                                        Dim angle As Double = userAttribute.RotationAttribute
                                        attRef.Oblique = angle
                                        'текстовый стиль
                                        Dim textStyleAttr As String = userAttribute.TextStyleAttribute
                                        If textStyleAttr.Trim.Length > 0 Then
                                            If acTextStyleTbl.Has(textStyleAttr) = True Then
                                                Dim idTextStyle As ObjectId = acTextStyleTbl.Item(textStyleAttr)
                                                attRef.TextStyleId = idTextStyle
                                            End If
                                        End If
                                        'цвет
                                        Dim colorInd As Integer = userAttribute.ColorAttribute
                                        If colorInd > -1 And colorInd < 257 Then
                                            attRef.ColorIndex = colorInd
                                        End If
                                        'положение
                                        Dim posAttribute As Point3d = New Point3d(userAttribute.XAttribute, userAttribute.YAttribute, 0)
                                        attRef.Position = posAttribute
                                    End If
                                End If
                            End If
                        Next i
                        acTrans.Commit()
                        writeAttributesInBlockReference = True
                    Catch ex As System.Exception
                    End Try
                Next
            Catch
                Exit Function
            End Try
        End Using
    End Function
    '-===================================================================================
    ''' <summary>Вычисляет смещение от Vert2 по лучу, противоположному биссектрисе направленного угла между
    ''' лучами на Vert1 и Vert3.</summary>
    ''' <param name="Vert1">Предыдущая вершина, задающая начальный луч угла.</param>
    ''' <param name="Vert2">Вершина угла и начало вектора смещения.</param>
    ''' <param name="Vert3">Следующая вершина, задающая конечный луч угла.</param>
    ''' <param name="Dist">Расстояние смещения в единицах чертежа.</param>
    ''' <returns>True при расчёте смещения. При исключении возвращает False и задаёт смещение (Dist, 0).</returns>
    ''' <remarks>В XAttribute и YAttribute сохраняются приращения. Для получения точки вставки прибавьте их к
    ''' координатам Vert2.</remarks>
    Public Function calculatePositionAttributes(ByVal Vert1 As Point2d, ByVal Vert2 As Point2d, ByVal Vert3 As Point2d, ByVal Dist As Double) As Boolean
        calculatePositionAttributes = False
        Try
            'определяем дирекционный угол на первую линию
            Dim Angle1 As Double = Vert2.GetVectorTo(Vert1).Angle
            'определяем дирекционый угол на вторую линию
            Dim Angle2 As Double = Vert2.GetVectorTo(Vert3).Angle
            'определяем внутренний угол
            Dim Angle As Double = Angle2 - Angle1
            If Angle < 0 Then Angle = Angle + Math.PI * 2 'если угол меньше 0 тогда добавим 360
            Dim Angle2D As Double = Angle / 2 'разделим угол пополам
            Dim Napravlenie As Double = Angle1 + Angle2D + Math.PI  'вычисляем дир.напраление
            If Napravlenie > Math.PI * 2 Then Napravlenie = Napravlenie - Math.PI * 2 'если угол больше 360 градусов
            'вычисляем координаты точки вставки атрибута
            Dim Dx As Double = Dist * Math.Cos(Napravlenie) 'вычисляем приращения координат
            Dim Dy As Double = Dist * Math.Sin(Napravlenie)
            XAttribute = Dx
            YAttribute = Dy
            Return True
        Catch ex As System.Exception
            XAttribute = Dist
            YAttribute = 0
        End Try
    End Function


End Class
