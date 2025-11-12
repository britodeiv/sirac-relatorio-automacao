' =================================================================
' PROCESSO AUTOMÁTICO DE RELATÓRIOS DE ADMISSÕES (EXEMPLO PÚBLICO)
' AUTOR: Deivid Brito (Versão Pública para Portfólio)
' DATA: 16/10/2025
' =================================================================
' ⚠️ AVISO:
' Este código foi adaptado para fins de portfólio. 
' Todos os nomes, e-mails, tabelas e caminhos foram anonimizados.
' =================================================================

Option Explicit

Public Sub Main()
    On Error GoTo TrataErro

    ' ============================================================
    ' CONFIGURAÇÕES INICIAIS
    ' ============================================================
    Dim CaminhoLog As String
    Dim PastaSalvar As String
    Dim CaminhoHTML As String

    PastaSalvar = "C:\Automacoes\Relatorios\"        ' Caminho de exemplo (ajuste conforme seu ambiente)
    CaminhoLog = UserPath & "RELATORIO_ADMISSAO_LOG_" & Format(Now, "yyyymmdd_HHNNSS") & ".txt"
    CaminhoHTML = PastaSalvar & "RELATORIO_ADMISSAO_" & Format(Now, "yyyymmdd_HHNNSS") & ".html"

    Call SalvaLog(CaminhoLog, "Processo iniciado às " & Now())

    ' ============================================================
    ' CONSULTA SQL (EXEMPLO GENÉRICO)
    ' ============================================================
    Dim qSql As Object
    Set qSql = NewQuery

    qSql.Clear
    qSql.Add("SELECT A.NOME, A.DATAADMISSAO, B.NOME AS CARGO")
    qSql.Add("FROM TABELA_FUNCIONARIOS A")
    qSql.Add("LEFT JOIN TABELA_CARGOS B ON A.CARGO = B.HANDLE")
    qSql.Add("WHERE A.DATAADMISSAO >= TRUNC(SYSDATE) - 7")
    qSql.Add("ORDER BY A.DATAADMISSAO DESC")

    qSql.Active = True

    If qSql.EOF Then
        Call SalvaLog(CaminhoLog, "Nenhum registro encontrado.")
        GoTo Fim
    End If

    Call SalvaLog(CaminhoLog, "Funcionários encontrados. Gerando HTML...")

    ' ============================================================
    ' MONTAGEM DO RELATÓRIO HTML
    ' ============================================================
    Dim HTML As String
    HTML = "<html><head><meta charset='UTF-8'>" & vbCrLf
    HTML = HTML & "<style>" & vbCrLf
    HTML = HTML & "body{font-family: Arial; background:#f5f5f5;}" & vbCrLf
    HTML = HTML & "table{border-collapse:collapse;width:100%;}" & vbCrLf
    HTML = HTML & "th,td{border:1px solid #ccc;padding:8px;text-align:left;}" & vbCrLf
    HTML = HTML & "th{background-color:#0056b3;color:white;}" & vbCrLf
    HTML = HTML & "</style></head><body>" & vbCrLf
    HTML = HTML & "<h2>Relatório de Admissões Recentes</h2>" & vbCrLf
    HTML = HTML & "<table>" & vbCrLf
    HTML = HTML & "<tr><th>Nome</th><th>Data de Admissão</th><th>Cargo</th></tr>" & vbCrLf

    While Not qSql.EOF
        HTML = HTML & "<tr>"
        HTML = HTML & "<td>" & qSql.FieldByName("NOME").AsString & "</td>"
        HTML = HTML & "<td>" & Format(qSql.FieldByName("DATAADMISSAO").AsDateTime, "dd/mm/yyyy") & "</td>"
        HTML = HTML & "<td>" & qSql.FieldByName("CARGO").AsString & "</td>"
        HTML = HTML & "</tr>" & vbCrLf
        qSql.Next
    Wend

    HTML = HTML & "</table></body></html>"

    ' ============================================================
    ' SALVAMENTO DO RELATÓRIO
    ' ============================================================
    Dim fso As Object, arquivoHTML As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set arquivoHTML = fso.CreateTextFile(CaminhoHTML, True)
    arquivoHTML.Write HTML
    arquivoHTML.Close

    Call SalvaLog(CaminhoLog, "Relatório salvo em: " & CaminhoHTML)

    ' ============================================================
    ' ENVIO DE E-MAIL (EXEMPLO GENÉRICO)
    ' ============================================================
    Dim aEmail As Object
    Set aEmail = NewMail

    aEmail.From = "relatorios@empresa.com"
    aEmail.SendTo = "destinatario@empresa.com"
    aEmail.Subject = "Relatório de Admissões - " & Format(Now, "dd/mm/yyyy")
    aEmail.HTMLBody = HTML
    aEmail.AttachFile CaminhoHTML
    aEmail.Send

    Call SalvaLog(CaminhoLog, "E-mail enviado com sucesso.")

Fim:
    Call SalvaLog(CaminhoLog, "Processo finalizado às " & Now())
    Exit Sub

' ============================================================
' TRATAMENTO DE ERROS
' ============================================================
TrataErro:
    Call SalvaLog(CaminhoLog, "Erro: " & Err.Description)
    Resume Fim
End Sub


' ============================================================
' FUNÇÃO DE LOG
' ============================================================
Sub SalvaLog(ByVal CaminhoLog As String, ByVal Texto As String)
    Dim fso As Object, arquivoLog As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
