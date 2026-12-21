Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices

Public Class AcadDataBase
    '==================================================================================
    'функция по Hangle объекта возвращает его ObjectID
    Public Shared Function getObjectIDByHandle(ByVal HandleString As String) As ObjectId
        Dim result As ObjectId = Nothing
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim db As Database = acDoc.Database
        If IsNothing(HandleString) = False Then
            If HandleString.Trim.Length > 1 Then
                Try
                    'получаем доступ к полилиниии в которую требуется внести изменения
                    Dim ln As Long = Convert.ToInt64(HandleString, 16)
                    Dim hn As Handle = New Handle(ln)
                    result = db.GetObjectId(False, hn, 0)
                Catch ex As Autodesk.AutoCAD.Runtime.Exception
                End Try
            End If
        End If
        Return result
    End Function
    'функция безопасно открывает объект на редактирование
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
