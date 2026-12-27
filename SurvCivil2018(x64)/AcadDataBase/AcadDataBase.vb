Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices

Public Class AcadDataBase
    ''' <summary>
    ''' Возвращает ObjectId по шестнадцатеричному Handle без открытия объекта.
    ''' Если не указаны ни транзакция, ни база, поиск выполняется в активном чертеже.
    ''' Для неверного Handle, удалённого объекта или неопределённой базы возвращает ObjectId.Null.
    ''' </summary>
    ''' <param name="HandleString">Handle объекта, например «1AF».</param>
    ''' <param name="acTrans">Обычная транзакция исходного чертежа. Функция её не завершает.</param>
    ''' <param name="db">База исходного чертежа. В цикле передавайте её явно, чтобы не перебирать базы.</param>
    ''' <remarks>
    ''' У DWG и его внешних ссылок может быть общий менеджер транзакций. В этом случае при передаче
    ''' acTrans необходимо указать и db, иначе результатом будет ObjectId.Null. Для OpenCloseTransaction
    ''' также требуется явная база. Пример: getObjectIDByHandle(handle, db:=polyline.Database).
    ''' </remarks>
    Public Shared Function getObjectIDByHandle(ByVal HandleString As String,
                                               Optional acTrans As Transaction = Nothing,
                                               Optional db As Database = Nothing) As ObjectId
        If String.IsNullOrWhiteSpace(HandleString) Then Return ObjectId.Null
        Dim text = HandleString.Trim()
        If text.StartsWith("0x", StringComparison.OrdinalIgnoreCase) Then text = text.Substring(2)
        Dim number As Long
        If Not Long.TryParse(text, Globalization.NumberStyles.AllowHexSpecifier,
                             Globalization.CultureInfo.InvariantCulture, number) OrElse number <= 0 Then Return ObjectId.Null

        Try
            db = ResolveHandleDatabase(acTrans, db)
            If db Is Nothing OrElse db.IsDisposed Then Return ObjectId.Null

            Dim id As ObjectId
            If Not db.TryGetObjectId(New Handle(number), id) OrElse id.IsNull OrElse Not id.IsValid OrElse
                id.IsErased OrElse id.IsEffectivelyErased Then Return ObjectId.Null
            Return id
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
            Return ObjectId.Null
        Catch ex As ObjectDisposedException
            Return ObjectId.Null
        End Try
    End Function

    Private Shared Function ResolveHandleDatabase(acTrans As Transaction, db As Database) As Database
        If acTrans Is Nothing Then Return If(db, Application.DocumentManager.MdiActiveDocument?.Database)
        If acTrans.IsDisposed Then Return Nothing
        ' У OpenCloseTransaction свойство TransactionManager вызывает eNotApplicable.
        If TypeOf acTrans Is OpenCloseTransaction Then Return db

        Dim manager = acTrans.TransactionManager
        If manager Is Nothing Then Return Nothing
        If db IsNot Nothing Then
            If db.IsDisposed OrElse Not manager.Equals(db.TransactionManager) Then Return Nothing
            Return db
        End If

        ' Один Handle может существовать в нескольких DWG. При неоднозначности не подставляем активный чертёж.
        Dim owner As Database = Nothing
        For Each candidate As Database In Database.GetAllDatabases()
            If candidate Is Nothing OrElse candidate.IsDisposed Then Continue For
            If Not manager.Equals(candidate.TransactionManager) Then Continue For
            If owner IsNot Nothing Then Return Nothing
            owner = candidate
        Next
        Return owner
    End Function

    ''' <summary>
    ''' Функция безопасно открывает объект на редактирование
    ''' </summary>
    ''' <param name="tr">Транзакция в которой предполагается открыть объект.</param>
    ''' <param name="id">Идентификатор объекта.</param>
    ''' <param name="errorMessage">Текст ошибки (если возникнет).</param>
    ''' <returns>
    ''' Возвращает объект открытый для редактирования
    ''' </returns>
    Public Shared Function OpenForWriteObject(tr As Transaction, id As ObjectId, ByRef errorMessage As String) As DBObject
        OpenForWriteObject = Nothing
        errorMessage = ""
        If tr Is Nothing Then
            errorMessage = "Transaction is Nothing"
            Return Nothing
        End If
        If id.IsNull Then
            errorMessage = "ObjectId is Null"
            Return Nothing
        End If
        If id.IsErased Then
            errorMessage = "ObjectId is Erased"
            Return Nothing
        End If
        Try
            Dim obj As DBObject = tr.GetObject(id, OpenMode.ForRead, False)
            If obj Is Nothing Then
                errorMessage = "GetObject returned Nothing"
                Return Nothing
            End If

            If Not obj.IsWriteEnabled Then
                obj.UpgradeOpen()
            End If
            Return obj
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
            errorMessage = String.Format("AutoCAD error: {0} ({1})", ex.ErrorStatus, ex.Message)
            Return Nothing
        Catch ex As System.Exception
            errorMessage = String.Format("Error: {0}", ex.Message)
            Return Nothing
        End Try
    End Function
End Class
