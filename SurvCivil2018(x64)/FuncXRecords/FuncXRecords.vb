Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.ApplicationServices
Imports System.Xml
Imports CadastralTools.StructureElement
Imports CadastralTools
Imports Autodesk.AutoCAD.Runtime
Imports Newtonsoft.Json.Linq
Imports Newtonsoft.Json

''' <summary>Читает и записывает StructureElement в именованных Xrecord словаря расширения примитива DWG.</summary>
''' <remarks>По умолчанию используется PROJECT_STRUCTURES. Вторая таблица CADASTRAL_OBJECT хранится
''' отдельно. Длинные значения KeyParameter разбиваются на части, остальные поля записываются целиком.
''' Класс не изменяет таблицы PropertySet и не сохраняет DWG на диск.</remarks>
Public Class FuncXRecords

    ''' <summary>Связывает служебные поля PropertySet с полями StructureElement.
    ''' GLOBALID и IDRNG соответствуют одному полю IdStructure.</summary>
    Private Shared ReadOnly serviceFields As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase) From {
        {"LABEL", "Description"}, {"NOTE", "Note"}, {"LOCALID", "IdElement"},
        {"GLOBALID", "IdStructure"}, {"IDRNG", "IdStructure"}}

    ''' <summary>Максимальная длина строки при записи KeyParameter в байтах UTF-8 с учётом имени поля и знака равенства.</summary>
    Private Const MaxStringBytes As Integer = 240
    Private Const ParameterName As String = "KeyParameter"
    Private Const PartPrefix As String = ParameterName & "_"
    Private Const CountName As String = PartPrefix & "Count"
    Private Const EncodingName As String = PartPrefix & "Encoding"
    Private Shared ReadOnly Utf8 As New System.Text.UTF8Encoding(False, True)

    ''' <summary>Подготавливает значение KeyParameter к записи и удаляет свойство ListCoord
    ''' из корня JSON-объекта, чтобы не дублировать координаты примитива.</summary>
    ''' <param name="value">Исходный текст или JSON из StructureElement.KeyParameter.</param>
    ''' <returns>Пустая строка для Nothing. При удалении ListCoord возвращает компактный JSON.
    ''' В остальных случаях сохраняет исходный текст, включая пробелы.</returns>
    ''' <exception cref="System.ArgumentException">В строке присутствует нулевой символ.</exception>
    Private Shared Function PrepareKeyParameter(value As String) As String
        If String.IsNullOrEmpty(value) Then Return String.Empty
        If value.IndexOf(ChrW(0)) >= 0 Then Throw New ArgumentException("В KeyParameter недопустим нулевой символ.")
        If value.Contains("ListCoord") AndAlso CadastralTools.JsonValidator.IsValidJson(value) Then
            Using reader As New JsonTextReader(New IO.StringReader(value)) With {.DateParseHandling = DateParseHandling.None}
                Dim obj = TryCast(JToken.ReadFrom(reader), JObject)
                If obj IsNot Nothing AndAlso obj.Remove("ListCoord") Then Return obj.ToString(Newtonsoft.Json.Formatting.None)
            End Using
        End If
        Return value
    End Function

    ''' <summary>Добавляет KeyParameter в буфер Xrecord одной строкой или последовательностью частей.</summary>
    ''' <param name="rb">Буфер, в который добавляются поля. Освобождает его вызывающий код.</param>
    ''' <param name="value">Значение после обработки методом PrepareKeyParameter.</param>
    ''' <remarks>Если строка вместе с префиксом занимает до 240 байт UTF-8, используется поле KeyParameter.
    ''' Для более длинных значений записываются KeyParameter_Count и части KeyParameter_001, KeyParameter_002
    ''' и далее. Граница части не разрывает символ UTF-8. Если длинный текст содержит суррогатные пары,
    ''' байты UTF-8 кодируются в Base64 с указанием KeyParameter_Encoding.</remarks>
    Private Shared Sub WriteKeyParameter(rb As ResultBuffer, value As String)
        Const prefix As String = ParameterName & "="
        Dim bytes = Utf8.GetBytes(value)
        If prefix.Length + bytes.Length <= MaxStringBytes Then
            rb.Add(New TypedValue(DxfCode.ExtendedDataAsciiString, prefix & value))
            Return
        End If

        ' При сохранении DXF AutoCAD 2024 заменяет суррогатные пары двумя символами U+FFFD.
        ' Только для таких длинных строк переносим байты UTF-8 в ASCII без потерь.
        For Each ch As Char In value
            If Char.IsSurrogate(ch) Then
                bytes = System.Text.Encoding.ASCII.GetBytes(Convert.ToBase64String(bytes))
                rb.Add(New TypedValue(DxfCode.Text, EncodingName & "=Base64"))
                Exit For
            End If
        Next

        Dim parts As New List(Of String)()
        Dim start As Integer = 0
        While start < bytes.Length
            Dim header = PartPrefix & (parts.Count + 1).ToString("D3", Globalization.CultureInfo.InvariantCulture) & "="
            ' В заголовке только ASCII. С ростом номера доступное место уменьшается.
            Dim finish = start + Math.Min(bytes.Length - start, MaxStringBytes - header.Length)
            While finish < bytes.Length AndAlso (bytes(finish) And &HC0) = &H80
                finish -= 1
            End While
            parts.Add(header & Utf8.GetString(bytes, start, finish - start))
            start = finish
        End While
        rb.Add(New TypedValue(DxfCode.Text, CountName & "=" & parts.Count.ToString(Globalization.CultureInfo.InvariantCulture)))
        For Each part In parts
            rb.Add(New TypedValue(DxfCode.Text, part))
        Next
    End Sub

    ''' <summary>Проверяет, относится ли поле к представлению KeyParameter в Xrecord.</summary>
    ''' <param name="name">Имя поля без знака равенства и значения.</param>
    ''' <returns>True для KeyParameter, полей количества и кодировки, а также частей с цифровым суффиксом.
    ''' Регистр не учитывается. Корректность номеров проверяет ReadKeyParameter.</returns>
    Private Shared Function IsParameterField(name As String) As Boolean
        If name.Equals(ParameterName, StringComparison.OrdinalIgnoreCase) OrElse
           name.Equals(EncodingName, StringComparison.OrdinalIgnoreCase) OrElse
           name.Equals(CountName, StringComparison.OrdinalIgnoreCase) Then Return True
        If Not name.StartsWith(PartPrefix, StringComparison.OrdinalIgnoreCase) OrElse name.Length = PartPrefix.Length Then Return False
        ' Поля с произвольным текстовым суффиксом не относятся к частям KeyParameter.
        For i As Integer = PartPrefix.Length To name.Length - 1
            If name(i) < "0"c OrElse name(i) > "9"c Then Return False
        Next
        Return True
    End Function

    ''' <summary>Восстанавливает KeyParameter из одиночного поля или полного набора пронумерованных частей.</summary>
    ''' <param name="rb">Буфер существующей записи. Порядок следования частей в буфере не важен.</param>
    ''' <returns>Исходный текст после объединения частей и декодирования Base64, если оно применялось.
    ''' При отсутствии полей KeyParameter возвращает пустую строку.</returns>
    ''' <exception cref="System.IO.InvalidDataException">Смешаны два формата, нарушена нумерация,
    ''' отсутствуют части, обнаружены повторы или неверные служебные поля.</exception>
    ''' <exception cref="System.FormatException">Значение с пометкой Base64 содержит некорректные данные.</exception>
    ''' <exception cref="System.Text.DecoderFallbackException">Декодированные байты не образуют текст UTF-8.</exception>
    Private Shared Function ReadKeyParameter(rb As ResultBuffer) As String
        Dim original As String = Nothing
        Dim encoded As Boolean = False
        Dim count As Integer = 0
        Dim parts As New SortedDictionary(Of Integer, String)()
        For Each item As TypedValue In rb
            Dim raw = TryCast(item.Value, String)
            If raw Is Nothing Then Continue For
            Dim separator = raw.IndexOf("="c)
            Dim name = If(separator < 0, raw, raw.Substring(0, separator)).Trim()
            If Not IsParameterField(name) Then Continue For
            If separator < 0 Then Throw New IO.InvalidDataException("Нет разделителя в поле " & name)
            Dim value = raw.Substring(separator + 1)
            If name.Equals(ParameterName, StringComparison.OrdinalIgnoreCase) Then
                If original IsNot Nothing Then Throw New IO.InvalidDataException("Повторное поле KeyParameter.")
                original = value
            ElseIf name.Equals(EncodingName, StringComparison.OrdinalIgnoreCase) Then
                If encoded OrElse value <> "Base64" Then Throw New IO.InvalidDataException("Ошибочная кодировка KeyParameter.")
                encoded = True
            ElseIf name.Equals(CountName, StringComparison.OrdinalIgnoreCase) Then
                If count <> 0 OrElse Not Integer.TryParse(value, Globalization.NumberStyles.None,
                        Globalization.CultureInfo.InvariantCulture, count) OrElse count < 1 Then
                    Throw New IO.InvalidDataException("Ошибочное или повторное поле KeyParameter_Count.")
                End If
            Else
                Dim index As Integer
                If Not Integer.TryParse(name.Substring(PartPrefix.Length), Globalization.NumberStyles.None,
                        Globalization.CultureInfo.InvariantCulture, index) OrElse index < 1 OrElse
                        parts.ContainsKey(index) OrElse value.Length = 0 Then
                    Throw New IO.InvalidDataException("Ошибочная или повторная часть KeyParameter: " & name)
                End If
                parts.Add(index, value)
            End If
        Next

        If Not encoded AndAlso count = 0 AndAlso parts.Count = 0 Then Return If(original, String.Empty)
        If original IsNot Nothing OrElse count = 0 OrElse parts.Count <> count Then
            Throw New IO.InvalidDataException("Неполный комплект частей KeyParameter или смешаны два формата записи.")
        End If
        Dim result As New System.Text.StringBuilder()
        Dim expected As Integer = 1
        For Each part In parts
            If part.Key <> expected Then Throw New IO.InvalidDataException("Отсутствует часть KeyParameter с номером " & expected)
            result.Append(part.Value)
            expected += 1
        Next
        If encoded Then Return Utf8.GetString(Convert.FromBase64String(result.ToString()))
        Return result.ToString()
    End Function

    ''' <summary>Обновляет отдельные поля существующей записи PROJECT_STRUCTURES, сохраняя остальные данные.</summary>
    ''' <param name="tr">Транзакция базы объекта. Её подтверждает или отменяет вызывающий код.</param>
    ''' <param name="ent">Примитив с существующим StructureElement и доступной для записи записью Xrecord.</param>
    ''' <param name="table">Ожидаемое имя таблицы tablePS. Пустое имя в самой записи трактуется как OBJECT.</param>
    ''' <param name="changes">Изменения по именам полей PropertySet. LABEL задаёт Description, NOTE — Note,
    ''' LOCALID — IdElement, GLOBALID и IDRNG — IdStructure. Остальные значения попадают в JSON KeyParameter.</param>
    ''' <returns>Словарь обновлённых полей StructureElement с новым значением KeyParameter.
    ''' Для обновления интерфейса используйте его после успешного сохранения изменений.</returns>
    ''' <remarks>Метод изменяет только Xrecord. Доступ к внешней ссылке, запись PropertySet и сохранение
    ''' DWG обеспечивает вызывающий код. Непустой KeyParameter должен содержать JSON-объект.</remarks>
    ''' <exception cref="System.InvalidOperationException">Запись отсутствует или пуста, имя таблицы
    ''' изменилось либо переданы разные значения GLOBALID и IDRNG.</exception>
    ''' <exception cref="System.IO.InvalidDataException">Нарушена структура частей KeyParameter.</exception>
    ''' <exception cref="Newtonsoft.Json.JsonReaderException">Не удалось прочитать JSON-объект параметров.</exception>
    Public Shared Function UpdateStructureProperties(tr As Transaction, ent As Entity, table As String,
                                                    changes As IDictionary(Of String, String)) As Dictionary(Of String, String)
        If ent.ExtensionDictionary.IsNull Then Throw New InvalidOperationException("У объекта отсутствует StructureElement.")
        Dim ext = DirectCast(tr.GetObject(ent.ExtensionDictionary, OpenMode.ForRead), DBDictionary)
        Dim key = StructureElement.tableXRecords.PROJECT_STRUCTURES.ToString()
        If Not ext.Contains(key) Then Throw New InvalidOperationException("Не найдена запись " & key)
        Dim rec = DirectCast(tr.GetObject(ext.GetAt(key), OpenMode.ForWrite), Xrecord)
        Dim updates As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
        Using previous = rec.Data, updated As New ResultBuffer()
            If previous Is Nothing Then Throw New InvalidOperationException("Пустая запись " & key)
            Dim json = ReadKeyParameter(previous)
            Dim storedTable As String = Nothing
            For Each pair As TypedValue In previous
                Dim raw = TryCast(pair.Value, String)
                If raw Is Nothing Then Continue For
                If raw.StartsWith("tablePS=", StringComparison.OrdinalIgnoreCase) Then storedTable = raw.Substring("tablePS=".Length)
            Next
            If String.IsNullOrWhiteSpace(storedTable) Then storedTable = "OBJECT"
            If Not String.Equals(storedTable.Trim(), table, StringComparison.OrdinalIgnoreCase) Then
                Throw New InvalidOperationException("Таблица StructureElement изменилась. Обновите дерево.")
            End If

            Dim parameters As New Dictionary(Of String, JToken)(StringComparer.OrdinalIgnoreCase)
            If Not String.IsNullOrWhiteSpace(json) Then
                Using reader As New JsonTextReader(New IO.StringReader(json)) With {.DateParseHandling = DateParseHandling.None}
                    For Each prop In JObject.Load(reader).Properties()
                        If Not serviceFields.ContainsKey(prop.Name) Then parameters(prop.Name) = prop.Value
                    Next
                End Using
            End If
            For Each change In changes
                Dim member As String = Nothing
                If serviceFields.TryGetValue(change.Key, member) Then
                    If updates.ContainsKey(member) AndAlso updates(member) <> change.Value Then
                        Throw New InvalidOperationException("GLOBALID и IDRNG задают разные значения IdStructure.")
                    End If
                    updates(member) = change.Value
                Else
                    parameters(change.Key) = New JValue(change.Value)
                End If
            Next
            updates(ParameterName) = PrepareKeyParameter(JsonConvert.SerializeObject(parameters, Newtonsoft.Json.Formatting.None))

            Dim remaining As New Dictionary(Of String, String)(updates, StringComparer.OrdinalIgnoreCase)
            remaining.Remove(ParameterName)
            For Each pair As TypedValue In previous
                Dim raw = TryCast(pair.Value, String)
                Dim separator = If(raw Is Nothing, -1, raw.IndexOf("="c))
                Dim name = If(separator > 0, raw.Substring(0, separator).Trim(), String.Empty)
                If IsParameterField(name) Then Continue For
                If Not updates.ContainsKey(name) Then
                    updated.Add(pair)
                ElseIf remaining.Remove(name) Then
                    updated.Add(New TypedValue(pair.TypeCode, name & "=" & updates(name)))
                End If
            Next
            For Each entry In remaining
                AddField(updated, entry.Key, entry.Value)
            Next
            WriteKeyParameter(updated, updates(ParameterName))
            rec.Data = updated
        End Using
        Return updates
    End Function


    ''' <summary>Читает StructureElement из указанной записи словаря расширения примитива
    ''' в собственной транзакции чтения.</summary>
    ''' <param name="entity">Примитив, которому принадлежит запись.</param>
    ''' <param name="dataXRecord">При успехе получает прочитанный StructureElement. При неудаче получает Nothing.</param>
    ''' <param name="nameTableXRecords">Имя записи в словаре. По умолчанию PROJECT_STRUCTURES.</param>
    ''' <param name="db">База примитива. Если она не передана, используется entity.Database.</param>
    ''' <returns>True, если запись прочитана. False при отсутствии объекта, базы, словаря или записи,
    ''' а также при ошибке восстановления параметров.</returns>
    ''' <remarks>IdObject берётся из текущего Handle примитива, PathDataBase — из имени файла базы.
    ''' В значениях полей сохраняются пробелы и знаки равенства после первого разделителя.</remarks>
    Public Shared Function getXRecords(ByVal entity As Entity, ByRef dataXRecord As StructureElement, Optional nameTableXRecords As StructureElement.tableXRecords = StructureElement.tableXRecords.PROJECT_STRUCTURES, Optional db As Database = Nothing) As Boolean
        dataXRecord = Nothing
        If entity Is Nothing Then Return False
        Dim database As Database = If(db, entity.Database)
        If database Is Nothing Then Return False
        Try
            Using tr As Transaction = database.TransactionManager.StartTransaction()
                Dim extId As ObjectId = entity.ExtensionDictionary
                If extId.IsNull Then Return False
                Dim userDict As DBDictionary = TryCast(tr.GetObject(extId, OpenMode.ForRead), DBDictionary)
                If userDict Is Nothing OrElse userDict.Count = 0 Then Return False
                Dim name As String = [Enum].GetName(GetType(StructureElement.tableXRecords), nameTableXRecords)
                If name Is Nothing Then Return False
                ' Сначала проверяем наличие ключа
                If Not userDict.Contains(name) Then Return False
                ' Затем безопасно получаем ObjectId
                Dim idKeyDict As ObjectId = userDict.GetAt(name)
                If idKeyDict.IsNull Then Return False
                Dim rec As Xrecord = TryCast(tr.GetObject(idKeyDict, OpenMode.ForRead), Xrecord)
                If rec Is Nothing Then Return False
                Using rb As ResultBuffer = rec.Data
                    If rb Is Nothing Then Return False
                    dataXRecord = New StructureElement With {.IdObject = entity.Handle.ToString(),
                                                              .PathDataBase = database.Filename,
                                                              .KeyParameter = ReadKeyParameter(rb)}
                    For Each tv As TypedValue In rb
                        Dim raw As String = TryCast(tv.Value, String)
                        If raw Is Nothing Then Continue For
                        Dim parts As String() = raw.Split(New Char() {"="c}, 2)
                        If parts.Length < 2 Then Continue For
                        Dim nameField As String = parts(0).Trim()
                        Dim valueZn As String = parts(1)   ' без Trim, если пробелы значимы
                        Select Case nameField
                            Case "Label"
                                dataXRecord.Label = valueZn
                            Case "ClassObject"
                                Dim tmp As StructureElement.classObject
                                dataXRecord.NameClassObject = If([Enum].TryParse(valueZn, tmp), tmp, classObject.OtherElement)
                            Case "TypeGeometry"
                                Dim tmp As StructureElement.typeGeometryObject
                                dataXRecord.TypeGeometry = If([Enum].TryParse(valueZn, tmp), tmp, typeGeometryObject.none)
                            Case "NameTypeObject"
                                Dim tmp As StructureElement.nameObject
                                dataXRecord.NameTypeObject = If([Enum].TryParse(valueZn, tmp), tmp, nameObject.OtherObject)
                            Case "TableObject"
                                dataXRecord.TableObject = valueZn
                            Case "Description"
                                dataXRecord.Description = valueZn
                            Case "tablePS"
                                dataXRecord.TablePS = valueZn
                            Case "IdStructure"
                                dataXRecord.IdStructure = valueZn
                            Case "IdElement"
                                dataXRecord.IdElement = valueZn
                            Case "Note"
                                dataXRecord.Note = valueZn
                        End Select
                    Next
                End Using
                Return True
            End Using
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
            System.Diagnostics.Debug.WriteLine("[getXRecords] " & ex.ToString())
            dataXRecord = Nothing
            Return False
        Catch ex As System.Exception
            System.Diagnostics.Debug.WriteLine("[getXRecords] " & ex.ToString())
            dataXRecord = Nothing
            Return False
        End Try
    End Function

    ''' <summary>Создаёт или полностью заменяет именованную запись StructureElement в собственной транзакции.</summary>
    ''' <param name="entityObject">Примитив с действующим ObjectId, доступный для записи.</param>
    ''' <param name="dataRecords">Данные для записи. Исходное значение KeyParameter в объекте не меняется.</param>
    ''' <param name="tableXRecords">Ключ записи в словаре расширения. По умолчанию PROJECT_STRUCTURES.</param>
    ''' <param name="db">База для открытия транзакции. По умолчанию используется entityObject.Database.</param>
    ''' <returns>True после подтверждения транзакции. False, если входных данных недостаточно
    ''' или записать объект не удалось.</returns>
    ''' <remarks>Словарь расширения при необходимости создаётся. Другие записи словаря сохраняются.
    ''' Для частичного изменения полей PROJECT_STRUCTURES используйте UpdateStructureProperties.</remarks>
    Public Shared Function setXRecords(ByRef entityObject As Entity, ByRef dataRecords As StructureElement, Optional ByVal tableXRecords As CadastralTools.StructureElement.tableXRecords = CadastralTools.StructureElement.tableXRecords.PROJECT_STRUCTURES, Optional db As Database = Nothing) As Boolean

        If entityObject Is Nothing OrElse dataRecords Is Nothing Then Return False

        Dim database As Database = If(db, entityObject.Database)
        If database Is Nothing Then Return False

        Try
            Using tr = database.TransactionManager.StartTransaction()
                If Not WriteStructure(tr, entityObject, dataRecords, tableXRecords) Then Return False
                tr.Commit()
                Return True
            End Using
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("[setXRecords] " & ex.ToString())
            Return False
        End Try
    End Function

    ''' <summary>Записывает StructureElement в транзакции вызывающего кода для пакетной обработки примитивов.</summary>
    ''' <param name="entityObject">Примитив из той же базы, что и переданная транзакция.</param>
    ''' <param name="dataRecords">Полный набор данных для замены или создания записи.</param>
    ''' <param name="tr">Открытая транзакция. Метод не подтверждает, не отменяет и не освобождает её.</param>
    ''' <param name="tableXRecords">Ключ записи. По умолчанию PROJECT_STRUCTURES.</param>
    ''' <returns>True, если данные переданы в Xrecord. При False вызывающий код решает,
    ''' нужно ли отменить транзакцию.</returns>
    ''' <remarks>Измеренное время операции добавляется в PerfReport под именем xrecords.</remarks>
    Public Shared Function setXRecords(ByRef entityObject As Entity, ByRef dataRecords As StructureElement, ByVal tr As Transaction, Optional ByVal tableXRecords As CadastralTools.StructureElement.tableXRecords = CadastralTools.StructureElement.tableXRecords.PROJECT_STRUCTURES) As Boolean
        If entityObject Is Nothing OrElse dataRecords Is Nothing OrElse tr Is Nothing Then Return False
        PerfReport.Sw.Restart()
        Try
            Return WriteStructure(tr, entityObject, dataRecords, tableXRecords)
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("[setXRecords] " & ex.ToString())
            Return False
        Finally
            PerfReport.Sw.Stop()
            PerfReport.Add("xrecords", PerfReport.Sw.ElapsedTicks)
        End Try
    End Function

    ''' <summary>Формирует единый для обеих перегрузок setXRecords буфер и записывает его
    ''' в словарь расширения примитива.</summary>
    ''' <param name="tr">Транзакция, в которой открываются примитив, словарь и Xrecord.</param>
    ''' <param name="entityObject">Примитив, из Handle которого берётся фактический IdObject.</param>
    ''' <param name="dataRecords">Поля StructureElement для сохранения. Путь к файлу базы не записывается.</param>
    ''' <param name="tableXRecords">Ключ создаваемой или заменяемой записи.</param>
    ''' <returns>True после присвоения данных. False, если объект не удалось получить как Entity.</returns>
    ''' <remarks>Перед заменой проверяет, можно ли восстановить прежний KeyParameter. Ошибки передаются
    ''' вызвавшей перегрузке setXRecords. Транзакция остаётся открытой.</remarks>
    Private Shared Function WriteStructure(tr As Transaction, entityObject As Entity, dataRecords As StructureElement,
                                           tableXRecords As StructureElement.tableXRecords) As Boolean
        Dim name = tableXRecords.ToString()
        Dim parameter = PrepareKeyParameter(dataRecords.KeyParameter)
        Using rb As New ResultBuffer()
            AddField(rb, "Label", dataRecords.Label)
            AddField(rb, "ClassObject", dataRecords.NameClassObject.ToString())
            AddField(rb, "TypeGeometry", dataRecords.TypeGeometry.ToString())
            AddField(rb, "NameTypeObject", dataRecords.NameTypeObject.ToString())
            AddField(rb, "TableObject", dataRecords.TableObject)
            AddField(rb, "Description", dataRecords.Description)
            WriteKeyParameter(rb, parameter)
            AddField(rb, "tablePS", dataRecords.TablePS)
            AddField(rb, "IdStructure", dataRecords.IdStructure)
            AddField(rb, "IdElement", dataRecords.IdElement)
            AddField(rb, "Note", dataRecords.Note)
            AddField(rb, "IdObject", entityObject.Handle.ToString())

            Dim entity = TryCast(tr.GetObject(entityObject.ObjectId, OpenMode.ForWrite), Entity)
            If entity Is Nothing Then Return False
            If entity.ExtensionDictionary.IsNull Then entity.CreateExtensionDictionary()
            Dim dict = DirectCast(tr.GetObject(entity.ExtensionDictionary, OpenMode.ForWrite), DBDictionary)
            If dict.Contains(name) Then
                Dim rec = DirectCast(tr.GetObject(dict.GetAt(name), OpenMode.ForWrite), Xrecord)
                Using oldData = rec.Data
                    If oldData IsNot Nothing Then ReadKeyParameter(oldData)
                End Using
                rec.Data = rb
            Else
                Using newRec As New Xrecord()
                    newRec.Data = rb
                    dict.SetAt(name, newRec)
                    tr.AddNewlyCreatedDBObject(newRec, True)
                End Using
            End If
            Return True
        End Using
    End Function

    ''' <summary>Добавляет в буфер Xrecord одно строковое поле в формате имя=значение с кодом DXF 1000.</summary>
    ''' <param name="rb">Формируемый буфер записи.</param>
    ''' <param name="name">Имя поля без разделителя.</param>
    ''' <param name="value">Значение поля. Nothing заменяется пустой строкой.</param>
    ''' <remarks>Деление строки на части выполняется отдельно только для KeyParameter.</remarks>
    Private Shared Sub AddField(rb As ResultBuffer, name As String, value As String)
        rb.Add(New TypedValue(DxfCode.ExtendedDataAsciiString, name & "=" & If(value, String.Empty)))
    End Sub
End Class
