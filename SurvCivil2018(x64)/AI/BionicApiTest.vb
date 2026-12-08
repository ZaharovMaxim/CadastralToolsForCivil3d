Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Runtime
Imports CadastralTools

Public Class BionicApiTest
    <CommandMethod("BIONICTEST")>
    Public Sub TestBionicApi()
        Dim document = Application.DocumentManager.MdiActiveDocument
        If document Is Nothing Then Return

        Dim editor = document.Editor
        Try
            Dim endpointOptions As New PromptStringOptions(
                vbLf & "Base URL Local Model API из настроек Bionic (например, http://localhost:1234/v1): ") With {
                .AllowSpaces = False
            }
            Dim endpointResult = editor.GetString(endpointOptions)
            If endpointResult.Status <> PromptStatus.OK Then Return
            Dim baseUrl = endpointResult.StringResult.Trim()

            'Ключ можно задать переменной среды BIONIC_API_KEY; если он не нужен — оставьте переменную пустой.
            Dim apiKey = Environment.GetEnvironmentVariable("BIONIC_API_KEY")
            editor.WriteMessage(vbLf & "Получаю список моделей Bionic…")
            Dim models = BionicApiClient.GetModels(baseUrl, apiKey)
            If models.Count = 0 Then Throw New InvalidOperationException("API доступен, но список моделей пуст.")

            editor.WriteMessage(vbLf & "Доступные модели:")
            For Each modelName In models
                editor.WriteMessage(vbLf & "  " & modelName)
            Next

            Dim modelOptions As New PromptStringOptions(vbLf & "Имя модели <" & models(0) & ">: ") With {
                .AllowSpaces = False,
                .UseDefaultValue = True,
                .DefaultValue = models(0)
            }
            Dim modelResult = editor.GetString(modelOptions)
            If modelResult.Status <> PromptStatus.OK AndAlso modelResult.Status <> PromptStatus.None Then Return
            Dim modelNameSelected = If(String.IsNullOrWhiteSpace(modelResult.StringResult), models(0), modelResult.StringResult.Trim())

            Dim promptOptions As New PromptStringOptions(vbLf & "Тестовый запрос нейросети: ") With {
                .AllowSpaces = True
            }
            Dim promptResult = editor.GetString(promptOptions)
            If promptResult.Status <> PromptStatus.OK Then Return
            If String.IsNullOrWhiteSpace(promptResult.StringResult) Then
                Throw New InvalidOperationException("Тестовый запрос не должен быть пустым.")
            End If

            editor.WriteMessage(vbLf & "Ожидаю ответ модели «" & modelNameSelected & "»…")
            Dim answer = BionicApiClient.SendChatCompletion(baseUrl, modelNameSelected, promptResult.StringResult, apiKey)
            editor.WriteMessage(vbLf & "Ответ Bionic:" & vbLf & answer)
        Catch ex As System.Exception
            editor.WriteMessage(vbLf & "Ошибка теста Bionic: " & ex.Message)
        End Try
    End Sub
End Class
