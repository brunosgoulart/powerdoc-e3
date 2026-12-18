Sub xc_PowerDoc_OnF_B_ConfigChanged()

' POWERDOC | MANUTENCAO DAS INSTRUCOES RECONHECIDAS
'
' Este script interpreta as frases recebidas do PowerDoc e cria os checks.
' O texto das instrucoes e mantido no PowerDoc; o menu e os IDs dos documentos
' ficam em button.vbs. Aqui sao mantidos o reconhecimento, os valores e as tags.
'
' ESQUELETO DO CODIGO (NA ORDEM DO ARQUIVO)
' 01 | xc_PowerDoc_OnF_B_ConfigChanged
'      Valida o disparo e DocID, consulta o PowerDoc, interpreta cada linha
'      e monta textos, checks, mensagem de autonomia e dimensoes da tela.
'      MontarClausulaAutonomia: comparacao e qualidade para o resumo final.
' 02 | ExtrairInstrucao
'      Aplica as regras por prioridade e retorna os dados da instrucao.
' 03 | Extrair* / Normalizar* / CodigoOperadorPowerDoc / NovoRegExp
'      Extrai referencias e locais, normaliza nomes e prepara operadores
'      e expressoes regulares usados pelas regras.
' 04 | ObterTag*: resolve as tags SCADA conforme equipamento e subestacao.
'      04.01 disjuntores; 04.02 potencia e religamento IVP/BTA;
'      04.03 PSD PGR/diferenca angular PGR e BTA; 04.04 potencia IRN;
'      04.05 tensao de barras; 04.06 estado N-1; 04.07 posicao de TAP.
' 05 | aspJSON
'      Interpreta as respostas JSON para acesso aos dados do documento.
' 06 | Vazia
'      Rotina sem implementacao.
'
' EDITAR UMA INSTRUCAO JA PREVISTA
' 1. Localize a regra no bloco 02, pela ordem abaixo:
'    02.01 abrir/fechar disjuntor; 02.02 sistema completo/N-1;
'    02.03 potencia IRN/PGR C1; 02.04 potencia IVP/PGR e BTA/PGR;
'    02.05 diferenca angular; 02.06 religamento tripolar (02.06.b LTs
'    UVN/SMS e ARE/UVN; 02.06.c fluxo LT ARE/GUO C1);
'    02.07 PSD dos transformadores; 02.08 faixa e igualdade de TAP;
'    02.09 comparacao numerica generica.
' 2. Para aceitar outra redacao da mesma instrucao, ajuste o padrao de
'    NovoRegExp da regra. Preserve a ordem dos grupos capturados: cada
'    SubMatches(n) e usado para identificar equipamento, SE ou referencia.
'    Na regra generica, as expressoes de comparacao ficam em ExtrairOperador
'    e ExtrairReferenciaNumerica (bloco 03); mantenha as duas coerentes.
' 3. Para mudar limite ou estado esperado, confira referencia_valor,
'    referencia_unidade, referencia_estado e operador_check na regra.
'    Operadores do check: 1 >, 2 >=, 3 =, 4 <=, 5 <.
'    Algumas referencias sao fixas na regra; outras vem da frase capturada.
'    EXCECAO GLOBAL: toda instrucao "fluxo de potencia ativa" usa sempre
'    potencia > 1 MW, definido somente em DefinirCriterioPotenciaAtiva.
'    Novas regras de fluxo devem chamar essa rotina, sem repetir o criterio.
' 4. Para trocar somente a leitura SCADA, edite a funcao do bloco 04:
'    04.01 ObterTagGPEDisjuntor (inclui BTA/PGR e numeros compartilhados);
'    04.02 ObterTagGPEPotenciaAtiva / ObterTagGPEReligamentoTripolar (IVP/BTA);
'    04.03 ObterTagGPEPSD (PGR) / ObterTagGPEDiferencaAngular (PGR/BTA);
'    04.04 ObterTagGPEPotenciaAtivaIRN (IRN);
'    04.05 ObterTagGPE (tensao de barras IVP/IRN/PGR/BTA);
'    04.06 ObterTagCLCN1 (estado N-1 IVP/IRN/PGR);
'    04.07 ObterTagGPETAP (posicao do TAP por SE e transformador).
'
' ADICIONAR EQUIPAMENTO A UMA INSTRUCAO PREVISTA
' Reutilize a regra existente e amplie seus equipamentos/circuitos aceitos,
' quando necessario; depois inclua o Case na funcao de tags correspondente.
' Exemplo: um novo disjuntor exige o numero em ObterTagGPEDisjuntor e sua tag
' de posicao. Se o numero existir em mais de uma SE, explicite a selecao por
' subestacao e preserve os retornos Else existentes para os demais casos.
' Para novos nomes de SE, confira tambem NormalizarSiglaSubestacao;
' para barras, confira NormalizarEquipamento e os testes locais do bloco 04.
' As leituras sao agrupadas pela SE da tag, que pode diferir do nome da LT.
'
' Se a instrucao exigir uma regra adicional, use uma regra semelhante do
' bloco 02 como modelo: padrao de texto, campos do dicionario, tag e retorno
' (Set ExtrairInstrucao = info / Exit Function). Posicione-a antes da regra
' generica, respeitando as prioridades existentes. Inclua seu mapeamento no
' bloco 04 e confira referencia_valor, tag_gpe e operador_check do novo caso.
'
' REMOVER OU DEIXAR DE VALIDAR UMA INSTRUCAO
' Para retirar a linha do documento, remova-a no PowerDoc.
' Para manter o texto visivel, mas sem check de um equipamento, remova seu
' mapeamento de tag e garanta que esse caso retorne "", sem cair em um Else
' que devolva outra tag. No N-1, tag vazia permite continuar nas outras regras.
' Para desativar uma regra inteira, revise tambem as regras seguintes:
' retirar seu reconhecimento pode fazer a frase cair na comparacao generica.
'
' CUIDADOS AO MANTER AS REGRAS
' A ordem do bloco 02 define prioridade; preserve os Exit Function e deixe
' a comparacao generica por ultimo. O dicionario de retorno e o mesmo para
' todas as regras (02.00). O bloco 01.06.b cria o check apenas se houver
' referencia_valor, tag_gpe e operador_check > 0; o texto e sempre exibido.
' Confira frases atendidas e nao atendidas, abrir/fechar, circuitos C1/C2,
' numeros compartilhados entre SEs, operador, referencia e caminho da tag.
' Valide no Elipse o texto e o check resultantes apos cada alteracao.
'

' ============================================================================
' 01 | EVENTO PRINCIPAL
' Etapas comentadas dentro do evento original.
' ============================================================================


    ' ------------------------------------------------------------------------
    ' 01.01 | Disparo e validacoes iniciais
    ' ------------------------------------------------------------------------
    Dim inicioExecucao
    inicioExecucao = Timer
    If Not F_B_Config Then Exit Sub
    F_B_Config = False

    If DocID = "" Then Exit Sub

    ' ------------------------------------------------------------------------
    ' 01.02 | Referencias de tela e inicializacao
    ' ------------------------------------------------------------------------
    Set scr = Parent
    Set margem = scr.Item("dwr_9")
    Set cabecalho = Item("dwr_8")

    Dim oJsonParser, instrucao, resultadoExtracao
    Dim textoAutonomia, temCheck, valorReferencia, origemCheck
    Dim condicaoVisibilidade, condicaoFechado
    Dim comparacoesAutonomia, qualidadesAutonomia, autonomiaIncompleta
    Dim comparacao, qualidade, condicaoONS, subestacaoTela
    Const mensagemRecompor = "Sistema apto para recomposição"
    Const mensagemDisponibilizar = "Sistema não apto para recomposição"
    Const mensagemInspecao = "Atenção: verifique os parâmetros manualmente"

    subestacaoTela = ObterSubestacaoTela(scr)
    Set oJsonParser = New aspJSON
    comparacoesAutonomia = ""
    qualidadesAutonomia = ""
    autonomiaIncompleta = False
    Set condicaoONS = NovoRegExp("\bcaso\s+o\s+ONS\s+solicite\b")

    ' ------------------------------------------------------------------------
    ' 01.03 | HTTP: consultar o ID do documento
    ' ------------------------------------------------------------------------
    powerDocServerAddressToGetID = _
        "http://middleware-powerdocs.ds55.local/integrations/v1/sharing?tag=" & DocID

    Set aj_XmlHttp = CreateObject("MSXML2.ServerXMLHTTP")
    aj_XmlHttp.Open "GET", powerDocServerAddressToGetID, False
    aj_XmlHttp.setTimeouts 5000, 5000, 5000, 5000
    aj_XmlHttp.setRequestHeader "Content-Type", "application/json"
    aj_XmlHttp.setRequestHeader "Authorization", _
        "Basic ZWxpcHNlOkJ2Y0VtcnJ4UVphWG9iaVg3ZEI0alhnS0VEdXFuOHREYXlBNlpxZElpL3ZOajdZdQ=="
    aj_XmlHttp.Send

    If aj_XmlHttp.Status <> 200 Then
        MsgBox "Erro " & aj_XmlHttp.Status & " na requisicao do ID."
        Exit Sub
    End If

    oJsonParser.LoadJSONString aj_XmlHttp.responseText
    idUpdated = oJsonParser.data("content").Item(0).Item("id")

    ' ------------------------------------------------------------------------
    ' 01.04 | HTTP: consultar o conteudo do documento
    ' ------------------------------------------------------------------------
    powerDocServerAddressToGetInstruction = _
        "http://middleware-powerdocs.ds55.local/integrations/v1/sharing/" & _
        idUpdated & "/content"

    Set aj_XmlHttp = CreateObject("MSXML2.ServerXMLHTTP")
    aj_XmlHttp.Open "GET", powerDocServerAddressToGetInstruction, False
    aj_XmlHttp.setTimeouts 5000, 5000, 5000, 5000
    aj_XmlHttp.setRequestHeader "Content-Type", "application/json"
    aj_XmlHttp.setRequestHeader "Authorization", _
        "Basic ZWxpcHNlOkJ2Y0VtcnJ4UVphWG9iaVg3ZEI0alhnS0VEdXFuOHREYXlBNlpxZElpL3ZOajdZdQ=="
    aj_XmlHttp.Send

    If aj_XmlHttp.Status <> 200 Then
        MsgBox "Erro " & aj_XmlHttp.Status & " na requisicao das instrucoes."
        Exit Sub
    End If

    oJsonParser.LoadJSONString aj_XmlHttp.responseText

    ' ------------------------------------------------------------------------
    ' 01.05 | Preparar linhas do documento
    ' ------------------------------------------------------------------------
    rows = oJsonParser.data("rows").Count

    ' ------------------------------------------------------------------------
    ' 01.06 | Percorrer instrucoes: interpretar, exibir e vincular check
    ' ------------------------------------------------------------------------
    For i = 0 To rows - 1
        instrucao = CStr(oJsonParser.data("rows").Item(i).Item(1))
        Set resultadoExtracao = ExtrairInstrucao(instrucao, CStr(DocID), subestacaoTela)

        ' 01.06.a | Texto da instrucao
        Set texto = scr.AddObject( _
            "Panel.DrawString", _
            True, _
            "texto00" _
        )

        texto.Value = instrucao
        texto.X = "900"
        texto.Y = (i + 1) * 1200
        ' Reservar 900 a esquerda para o check e 300 a direita.
        texto.Width = scr.Width - 1200
        texto.Height = "1200"
        texto.Multiline = True
        texto.WordWrap = True
        texto.StretchText = False
        texto.TextAlignment = 0
        texto.VertTextAlignment = 1
        texto.TextFont.Name = "Arial"
        texto.TextFont.Size = 9
        texto.TextFont.Bold = False
        texto.TextColor = RGB(90, 90, 90)
        texto.BringToFront()

        ' 01.06.b | Check somente quando referencia, tag e operador existem
        temCheck = Trim(CStr(resultadoExtracao("referencia_valor"))) <> "" And _
                   Trim(CStr(resultadoExtracao("tag_gpe"))) <> "" And _
                   resultadoExtracao("operador_check") > 0

        If temCheck Then
            ' PowerDoc aceita ponto ou virgula; CDbl usa o locale do Viewer.
            valorReferencia = CDbl(Replace(Replace( _
                resultadoExtracao("referencia_valor"), ",", "."), _
                ".", Mid(CStr(1.5), 2, 1)))

            Set check = scr.AddObject( _
                "cot-xclib-powerdoc.xc_PowerDoc_Check", _
                True, _
                "check00" _
            )

            check.Visible = False
            check.param_LogicalOperator = _
                CInt(resultadoExtracao("operador_check"))

            check.X = "300"
            ' Centralizar o icone pela altura real na mesma faixa do texto.
            check.Y = texto.Y + (texto.Height - check.Height) / 2
            check.param_PowerDoc = valorReferencia
            origemCheck = CStr(resultadoExtracao("tag_gpe"))

            comparacao = MontarClausulaAutonomia(resultadoExtracao, valorReferencia, qualidade)
            condicaoVisibilidade = qualidade

            If resultadoExtracao("tipo") = "VERIFICACAO_FAIXA_TAP" Or _
               resultadoExtracao("tipo") = "VERIFICACAO_IGUALDADE_TAP" Then
                origemCheck = "IIf(" & comparacao & ", 1, 0)"
                check.param_PowerDoc = 1
            End If

            ' Varios transformadores: o check le a menor potencia e usa "Potencia > 1".
            If resultadoExtracao("tipo") = "VERIFICACAO_POTENCIA_MULTI" Then
                origemCheck = MontarMenorPotencia(origemCheck)
            End If

            ' Para disjuntores, o icone indica posicao fechada, nao a execucao da manobra.
            If resultadoExtracao("tipo") = "ACAO" Then
                condicaoFechado = "(" & origemCheck & ".Value = 1)"
                origemCheck = "IIf(" & condicaoFechado & ", 1, 0)"
                check.param_PowerDoc = 1
                condicaoVisibilidade = qualidade & " And " & condicaoFechado
            End If

            temCheck = False
            If comparacao <> "" And qualidade <> "" Then
                temCheck = VincularMedicaoCheck(check, origemCheck)
                If temCheck Then temCheck = VincularVisibilidadeCheck(check, condicaoVisibilidade)
            End If
            If temCheck Then
                check.BringToFront()
            End If
        End If

        ' 01.06.c | Conferir a cobertura de todas as instrucoes nao vazias.
        ' Disjuntores e etapas condicionadas ao ONS entram apenas na cobertura.
        If Trim(instrucao) <> "" Then
            If Not temCheck Then
                autonomiaIncompleta = True
            ElseIf resultadoExtracao("tipo") <> "ACAO" And Not condicaoONS.Test(instrucao) Then
                If comparacoesAutonomia <> "" Then
                    comparacoesAutonomia = comparacoesAutonomia & " And "
                    qualidadesAutonomia = qualidadesAutonomia & " And "
                End If
                comparacoesAutonomia = comparacoesAutonomia & comparacao
                qualidadesAutonomia = qualidadesAutonomia & qualidade
            End If
        End If
    Next

    ' ------------------------------------------------------------------------
    ' 01.07 | Resumo informativo das condicoes, sem comando de manobra
    ' ------------------------------------------------------------------------
    Dim corRecompor, corDisponibilizar, corInspecao, condicaoAutonomia
    ' Ajustar aqui as cores de cada mensagem do resumo.
    corRecompor = RGB(0, 128, 0)
    corDisponibilizar = RGB(170, 0, 0)
    corInspecao = RGB(170, 0, 0)

    Set textoAutonomia = scr.AddObject( _
        "Panel.DrawString", _
        True, _
        "autonomia00" _
    )

    textoAutonomia.Value = mensagemDisponibilizar
    textoAutonomia.X = "900"
    textoAutonomia.Y = (rows + 1) * 1200
    ' Margens iguais para centralizar o texto no popup.
    textoAutonomia.Width = scr.Width - 1800
    textoAutonomia.Height = "1200"
    textoAutonomia.Multiline = True
    textoAutonomia.WordWrap = True
    textoAutonomia.StretchText = False
    textoAutonomia.TextAlignment = 1
    textoAutonomia.VertTextAlignment = 1
    textoAutonomia.TextFont.Name = "Arial"
    textoAutonomia.TextFont.Size = 9
    textoAutonomia.TextFont.Bold = True
    textoAutonomia.TextFont.Underline = True
    textoAutonomia.TextColor = corDisponibilizar
    textoAutonomia.BringToFront()

    ' Se faltar um check, nao vincular o texto a uma conclusao parcial.
    If autonomiaIncompleta Then
        textoAutonomia.Value = mensagemInspecao
        textoAutonomia.TextColor = corInspecao
    ElseIf comparacoesAutonomia <> "" Then
        ' Qualidade ruim em algum ponto: nao concluir apto/nao apto.
        condicaoAutonomia = "IIf((" & qualidadesAutonomia & "), IIf(" & comparacoesAutonomia & _
            ", """ & mensagemRecompor & """, """ & mensagemDisponibilizar & """), """ & _
            mensagemInspecao & """)"
        textoAutonomia.Links.CreateLink "Value", condicaoAutonomia, 0
        textoAutonomia.Links.CreateLink "TextColor", _
            "IIf((" & qualidadesAutonomia & "), IIf(" & comparacoesAutonomia & ", " & _
            CStr(corRecompor) & ", " & CStr(corDisponibilizar) & "), " & _
            CStr(corInspecao) & ")", 0
    End If

    ' ------------------------------------------------------------------------
    ' 01.08 | Dimensoes da tela, margem e cabecalho
    ' ------------------------------------------------------------------------
    ' Mesma altura calculada em TamanhoTela nos botoes: autonomia e rodape.
    scr.Height = ((rows + 2) * 1200) + 800

    margem.Width = scr.Width
    margem.Height = scr.Height

    cabecalho.Width = scr.Width

    Item("titulo").X = 0
    Item("titulo").Width = scr.Width
    Item("titulo").P_L_Align = 1

    Item("data").X = 0
    Item("data").Width = scr.Width
    Item("data").P_L_Align = 2

    ' ------------------------------------------------------------------------
    ' 01.09 | Data de leitura e vinculo do titulo
    ' ------------------------------------------------------------------------
    auxTxt = "Leitura: " & _
        Right("0" & Day(Now), 2) & "/" & _
        Right("0" & Month(Now), 2) & "/" & _
        Year(Now) & " - " & _
        Right("0" & Hour(Now), 2) & "h" & _
        Right("0" & Minute(Now), 2) & "min" & _
        Right("0" & Second(Now), 2) & "s"

    Item("titulo").Links.RemoveLink "P_S_TXT"
    Item("titulo").Links.CreateLink "P_S_TXT", "Parent.P_S_Titulo"
    Item("data").P_S_TXT = auxTxt

    MostrarTempoExecucao scr, inicioExecucao
End Sub


Sub MostrarTempoExecucao(ByVal tela, ByVal inicioExecucao)
    Dim duracao

    Set duracao = tela.AddObject("Panel.DrawString", True, "tempoExecucao00")
    duracao.X = 900
    duracao.Y = tela.Height - 700
    duracao.Width = tela.Width - 1800
    duracao.Height = 550
    duracao.StretchText = False
    duracao.VertTextAlignment = 1
    duracao.TextFont.Name = "Arial"
    duracao.TextFont.Size = 8
    duracao.TextColor = RGB(90, 90, 90)
    duracao.BringToFront()
    duracao.Value = "Tempo total: " & TempoDecorridoMs(inicioExecucao, Timer) & " ms"
End Sub


Function TempoDecorridoMs(ByVal inicio, ByVal fim)
    Dim segundos
    segundos = CDbl(fim) - CDbl(inicio)
    If segundos < 0 Then segundos = segundos + 86400
    TempoDecorridoMs = CLng(segundos * 1000)
End Function


Function MontarMenorPotencia(ByVal tagsAbs)
    Dim medidas, medida, atual, proxima

    atual = ""
    medidas = Split(tagsAbs, " And ")
    For Each medida In medidas
        proxima = "Abs(" & Mid(medida, 5, Len(medida) - 5) & ".Value)"
        If atual = "" Then
            atual = proxima
        Else
            atual = "IIf(" & atual & " < " & proxima & ", " & atual & ", " & proxima & ")"
        End If
    Next
    MontarMenorPotencia = atual
End Function


Function VincularMedicaoCheck(ByVal check, ByVal origem)
    Dim vinculo
    On Error Resume Next
    Set vinculo = Nothing
    Set vinculo = check.Links.CreateLink("scada_Measurement", origem, 0)
    VincularMedicaoCheck = Not (vinculo Is Nothing)
    On Error GoTo 0
End Function


Function VincularVisibilidadeCheck(ByVal check, ByVal condicao)
    Dim vinculo
    On Error Resume Next
    Set vinculo = Nothing
    Set vinculo = check.Links.CreateLink("Visible", condicao, 0)
    VincularVisibilidadeCheck = Not (vinculo Is Nothing)
    On Error GoTo 0
End Function


Function MontarFaixaTAP(ByVal info)
    Dim valor
    valor = info("tag_gpe") & ".Value"
    MontarFaixaTAP = "(" & valor & " >= " & info("referencia_valor") & _
        " And " & valor & " <= " & info("referencia_maxima") & ")"
End Function


Function MontarClausulaAutonomia(ByVal info, ByVal valorReferencia, ByRef qualidade)
    Dim tagGPE, medida, medidas, operador, valor

    MontarClausulaAutonomia = ""
    qualidade = ""
    operador = info("operador")
    If CodigoOperadorPowerDoc(operador) <> info("operador_check") Then Exit Function
    If info("operador_check") = 0 Then Exit Function

    tagGPE = Trim(CStr(info("tag_gpe")))
    If tagGPE = "" Then Exit Function

    If info("tipo") = "VERIFICACAO_FAIXA_TAP" Then
        qualidade = "OPCIsGood(" & tagGPE & ".Quality)"
        MontarClausulaAutonomia = MontarFaixaTAP(info)
        Exit Function
    End If

    If info("tipo") = "VERIFICACAO_IGUALDADE_TAP" Then
        medidas = Split(info("tag_gpe_secundaria"), " And ")
        If info("tag_gpe_secundaria") = "" Then Exit Function
        qualidade = "OPCIsGood(" & tagGPE & ".Quality)"
        valor = ""
        For Each medida In medidas
            If medida = "" Or medida = tagGPE Then
                qualidade = ""
                Exit Function
            End If
            qualidade = qualidade & " And OPCIsGood(" & medida & ".Quality)"
            If valor <> "" Then valor = valor & " And "
            valor = valor & tagGPE & ".Value = " & medida & ".Value"
        Next
        MontarClausulaAutonomia = "(" & valor & ")"
        Exit Function
    End If

    ' Varios transformadores: cada medida precisa atender ao criterio.
    If info("tipo") = "VERIFICACAO_POTENCIA_MULTI" Then
        medidas = Split(tagGPE, " And ")
        valor = ""
        For Each medida In medidas
            If Left(medida, 4) <> "Abs(" Or Right(medida, 1) <> ")" Then
                qualidade = ""
                MontarClausulaAutonomia = ""
                Exit Function
            End If
            If qualidade <> "" Then qualidade = qualidade & " And "
            If valor <> "" Then valor = valor & " And "
            qualidade = qualidade & "OPCIsGood(" & Mid(medida, 5, Len(medida) - 5) & ".Quality)"
            valor = valor & "(Abs(" & Mid(medida, 5, Len(medida) - 5) & ".Value) " & operador & " " & _
                Replace(CStr(valorReferencia), ",", ".") & ")"
        Next
        MontarClausulaAutonomia = "(" & valor & ")"
        Exit Function
    End If

    ' Tags combinadas com And: valor e qualidade de cada medida.
    If InStr(tagGPE, " And ") > 0 Then
        medidas = Split(tagGPE, " And ")
        valor = "(" & medidas(0) & ".Value And " & medidas(1) & ".Value)"
        qualidade = "OPCIsGood(" & medidas(0) & ".Quality) And " & _
            "OPCIsGood(" & medidas(1) & ".Quality)"
        MontarClausulaAutonomia = "(" & valor & " " & operador & " " & _
            Replace(CStr(valorReferencia), ",", ".") & ")"
        Exit Function
    End If

    ' Quando houver Abs, a qualidade pertence a medida original.
    If Left(tagGPE, 4) = "Abs(" And Right(tagGPE, 1) = ")" Then
        medida = Mid(tagGPE, 5, Len(tagGPE) - 5)
        valor = "Abs(" & medida & ".Value)"
    Else
        medida = tagGPE
        valor = medida & ".Value"
    End If

    qualidade = "OPCIsGood(" & medida & ".Quality)"
    MontarClausulaAutonomia = "(" & valor & " " & operador & " " & _
        Replace(CStr(valorReferencia), ",", ".") & ")"
End Function


' ============================================================================
' 02 | REGRAS DE INTERPRETACAO
' Manter a prioridade e os pontos de retorno.
' ============================================================================

Function ExtrairInstrucao(ByVal frase, ByVal docIdPowerDoc, ByVal subestacaoTela)

    ' A prioridade das regras e parte do comportamento. Nao reagrupar por SE.
    ' A regra N-1 so retorna se encontrar tag; caso contrario, o fluxo continua.

    Dim info, texto, re, correspondencias
    Dim operador, circuito, subestacao, linha, linhaBTA, tagTAP1, tagTAP2
    Dim subestacaoDocumento, subestacaoLocal
    Dim numeroTAP3, tagTAP3, numeroFluxo2, tagFluxo2

    subestacaoDocumento = ObterSubestacaoDocumento(docIdPowerDoc)
    subestacaoLocal = ResolverSubestacaoLocal(subestacaoTela, subestacaoDocumento)

    ' ------------------------------------------------------------------------
    ' 02.00 | Contrato de retorno: dicionario de dados da instrucao
    ' ------------------------------------------------------------------------
    Set info = CreateObject("Scripting.Dictionary")

    info.Add "tipo", "NAO_IDENTIFICADO"
    info.Add "medida", ""
    info.Add "equipamento", ""
    info.Add "local", ""
    info.Add "operador", ""
    info.Add "referencia_valor", ""
    info.Add "referencia_maxima", ""
    info.Add "referencia_unidade", ""
    info.Add "referencia_estado", ""
    info.Add "acao", ""
    info.Add "valor_nominal", ""
    info.Add "tag_gpe", ""
    info.Add "tag_gpe_secundaria", ""
    info.Add "operador_check", 0

    texto = Trim(frase)

    ' ------------------------------------------------------------------------
    ' 02.01 | REGRA 1: abrir/fechar disjuntor | todas as SEs mapeadas
    ' ------------------------------------------------------------------------
    Set re = NovoRegExp( _
        "^\s*(?:(?:solicitar\s+para\s+COPEL\s+GET)\s+)?" & _
        "(fechar|abrir)\s+(?:o\s+)?disjuntor\s+([A-Za-z0-9_-]+)" & _
        "(?:\s+(?:na|da|em)\s+(?:SE\s+)?" & _
        "(IVP|PGR|PGS|SMS|IRN|BTA|CRN|GUO|AREIA|ARE|BATEIAS|IVAIPOR[AÃ]|PONTA\s+GROSSA|IRATI\s+NORTE|CASTRO\s+NORTE|GUARAPUAVA\s+OESTE|" & _
        "UVN|UNI[ÃA]O\s+(?:DA|DE)\s+VIT[ÓO]RIA(?:\s+NORTE)?)\b)?" _
    )

    Set correspondencias = re.Execute(texto)

    If correspondencias.Count > 0 Then
        info("tipo") = "ACAO"
        info("acao") = LCase(correspondencias(0).SubMatches(0))
        info("medida") = "Estado do disjuntor"
        info("equipamento") = _
            "Disjuntor " & correspondencias(0).SubMatches(1)
        info("operador") = "="
        info("operador_check") = 3

        subestacao = NormalizarSiglaSubestacao( _
            correspondencias(0).SubMatches(2) _
        )

        If info("acao") = "fechar" Then
            info("referencia_valor") = "1"
            info("referencia_estado") = "Fechado"
        Else
            info("referencia_valor") = "0"
            info("referencia_estado") = "Aberto"
        End If

        If subestacao = "" And (subestacaoTela = "UVN" Or subestacaoDocumento = "UVN" Or _
            subestacaoTela = "IRN" Or subestacaoDocumento = "IRN" Or _
            subestacaoTela = "CRN" Or subestacaoDocumento = "CRN" Or _
            subestacaoTela = "GUO" Or subestacaoDocumento = "GUO") Then
            If subestacaoLocal <> "" Then
                info("local") = "SE " & subestacaoLocal
                info("tag_gpe") = ObterTagGPEDisjuntor(correspondencias(0).SubMatches(1), subestacaoLocal)
            End If
        Else
            If subestacao <> "" Then info("local") = "SE " & subestacao
            info("tag_gpe") = ObterTagGPEDisjuntor(correspondencias(0).SubMatches(1), subestacao)
        End If

        Set ExtrairInstrucao = info
        Exit Function
    End If

    ' N-1: individual por subestacao e, em PGR, por grupo de barras.
    ' ------------------------------------------------------------------------
    ' 02.02 | REGRA 2: sistema completo / N-1 | IVP, IRN e PGR
    ' ------------------------------------------------------------------------
    Set re = NovoRegExp( _
        "\bsistema\s+completo\b.*?\bN-?1\b.*?" & _
        "\b(?:barra|barramento)\s+(BR(?:10|07)B(?:PT|[ABPT]))\b.*?" & _
        "\bSE\s+(.+)$" _
    )

    Set correspondencias = re.Execute(texto)

    If correspondencias.Count > 0 Then
        info("tipo") = "VERIFICACAO_DE_ESTADO"
        info("medida") = "Sistema completo ou N-1"
        info("equipamento") = _
            "Barra " & UCase(correspondencias(0).SubMatches(0))
        info("local") = _
            "SE " & Trim(correspondencias(0).SubMatches(1))
        info("operador") = "="
        info("operador_check") = 3
        info("referencia_valor") = "1"
        info("referencia_estado") = "N-1 atendido"
        info("tag_gpe") = ObterTagCLCN1( _
            info("local"), _
            info("equipamento"), _
            NovoRegExp("\(\s*LT\s+e\s+TR\s*\)|\(\s*de\s+TR\s*\)").Test(texto), _
            NovoRegExp("\bLT\s+ou\s+TR\b").Test(texto) _
        )

        If info("tag_gpe") <> "" Then
            Set ExtrairInstrucao = info
            Exit Function
        End If
    End If

    ' Potencia ativa da LT IRN/PGR C1.
    ' ------------------------------------------------------------------------
    ' 02.03 | REGRA 3: potencia ativa LT IRN/PGR C1 | IRN
    ' ------------------------------------------------------------------------
    Set re = NovoRegExp( _
        "\bfluxo\s+de\s+pot.ncia\s+ativa\b.*?" & _
        "\bLT\s+IRN/PGR\s+C1\b" _
    )

    Set correspondencias = re.Execute(texto)

    If correspondencias.Count > 0 Then
        info("tipo") = "VERIFICACAO_NUMERICA"
        info("medida") = "Potencia ativa"
        info("equipamento") = "LT IRN/PGR C1"
        info("local") = "SE Irati Norte"
        DefinirCriterioPotenciaAtiva info
        info("tag_gpe") = ObterTagGPEPotenciaAtivaIRN("C1")

        Set ExtrairInstrucao = info
        Exit Function
    End If

    ' ------------------------------------------------------------------------
    ' 02.04 | REGRA 4: potencia ativa IVP/PGR C1/C2 e BTA/PGR C2
    ' ------------------------------------------------------------------------
    Set re = NovoRegExp( _
        "\bfluxo\s+de\s+pot.ncia\s+ativa\b.*?" & _
        "\bLT\s+(PGR(?:[\s/–-]+BTA)?|BTA[\s/–-]+PGR)\s+C([12])\b" _
    )

    Set correspondencias = re.Execute(texto)

    If correspondencias.Count > 0 Then
        linha = correspondencias(0).SubMatches(0)
        linhaBTA = InStr(1, linha, "BTA", vbTextCompare) > 0
        circuito = "C" & correspondencias(0).SubMatches(1)

        info("tipo") = "VERIFICACAO_NUMERICA"
        info("medida") = "Potencia ativa"
        info("equipamento") = "LT " & linha & " " & circuito
        If linhaBTA Then info("local") = "SE Bateias"
        DefinirCriterioPotenciaAtiva info
        info("tag_gpe") = ObterTagGPEPotenciaAtiva(circuito, linhaBTA)

        Set ExtrairInstrucao = info
        Exit Function
    End If

    ' ------------------------------------------------------------------------
    ' 02.05 | REGRA 5: diferenca angular LT / barra BR10BA | PGR e BTA
    ' ------------------------------------------------------------------------
    Set re = NovoRegExp( _
        "\bdiferen\S*a\s+angular\b.*?" & _
        "\bLT\s+(PGR(?:[\s/–-]+BTA)?|BTA[\s/–-]+PGR)\s+C([12])\b.*?" & _
        "\bbarra\s+BR10BA\b.*?" & _
        "\bSE\s+(?:Ponta\s+Grossa|(Bateias|BTA))\b.*?" & _
        "(?:inferior\s+a|menor\s+que)\s*" & _
        "([0-9]+(?:[\.,][0-9]+)?)" _
    )

    Set correspondencias = re.Execute(texto)

    If correspondencias.Count > 0 Then
        linha = correspondencias(0).SubMatches(0)
        linhaBTA = InStr(1, linha, "BTA", vbTextCompare) > 0
        circuito = "C" & correspondencias(0).SubMatches(1)

        info("tipo") = "VERIFICACAO_NUMERICA"
        info("medida") = "Diferenca angular"
        info("equipamento") = _
            "LT " & linha & " " & circuito & " / Barra BR10BA"
        subestacao = "PGR"
        info("local") = "SE Ponta Grossa"
        If correspondencias(0).SubMatches(2) <> "" Then
            subestacao = "BTA"
            info("local") = "SE Bateias"
        End If
        info("operador") = "<"
        info("operador_check") = 5
        info("referencia_valor") = _
            correspondencias(0).SubMatches(3)
        info("referencia_unidade") = "graus"
        info("tag_gpe") = ObterTagGPEDiferencaAngular(circuito, subestacao, linhaBTA)

        Set ExtrairInstrucao = info
        Exit Function
    End If

    ' ------------------------------------------------------------------------
    ' 02.06 | REGRA 6: religamento tripolar LT PGR C1/C2 (IVP) ou BTA/PGR C2 (BTA)
    ' ------------------------------------------------------------------------
    Set re = NovoRegExp( _
        "\bhabilitar\s+o\s+religamento\s+tripolar\b.*?" & _
        "\bLT\s+(PGR(?:[\s/–-]+BTA)?|BTA[\s/–-]+PGR)\s+C([12])\b" _
    )

    Set correspondencias = re.Execute(texto)

    If correspondencias.Count > 0 Then
        linha = correspondencias(0).SubMatches(0)
        linhaBTA = InStr(1, linha, "BTA", vbTextCompare) > 0
        circuito = "C" & correspondencias(0).SubMatches(1)

        info("tipo") = "VERIFICACAO_DE_ESTADO"
        If linhaBTA Then info("local") = "SE Bateias"
        info("medida") = "Religamento tripolar"
        info("equipamento") = "LT " & linha & " " & circuito
        info("operador") = "="
        info("operador_check") = 3
        info("referencia_valor") = "1"
        info("referencia_estado") = "Habilitado"
        info("tag_gpe") = ObterTagGPEReligamentoTripolar(circuito, linhaBTA)

        Set ExtrairInstrucao = info
        Exit Function
    End If

    ' ------------------------------------------------------------------------
    ' 02.06.b | REGRA 6B: religamento tripolar nas LTs UVN/SMS e ARE/UVN
    ' ------------------------------------------------------------------------
    Set re = NovoRegExp( _
        "\bhabilitar\s+o\s+religamento\s+tripolar\b.*?" & _
        "\bLT\s+(UVN[\s/–-]+SMS|SMS[\s/–-]+UVN|ARE[\s/–-]+UVN|UVN[\s/–-]+ARE)\b" _
    )

    Set correspondencias = re.Execute(texto)

    If correspondencias.Count > 0 Then
        linha = correspondencias(0).SubMatches(0)

        info("tipo") = "VERIFICACAO_DE_ESTADO"
        info("medida") = "Religamento tripolar"
        info("equipamento") = "LT " & linha
        info("operador") = "="
        info("operador_check") = 3
        info("referencia_valor") = "1"
        info("referencia_estado") = "Habilitado"
        info("tag_gpe") = ObterTagGPEReligamentoTripolarUVN(linha)

        Set ExtrairInstrucao = info
        Exit Function
    End If

    ' ------------------------------------------------------------------------
    ' 02.06.c | REGRA 6C: potencia ativa da LT ARE/GUO C1 (medida nas duas pontas)
    ' ------------------------------------------------------------------------
    Set re = NovoRegExp( _
        "\bfluxo\s+de\s+pot.ncia\s+ativa\b.*?" & _
        "\bLT\s+(?:ARE[\s/–-]+GUO|GUO[\s/–-]+ARE)\s+C1\b" _
    )

    Set correspondencias = re.Execute(texto)

    If correspondencias.Count > 0 Then
        info("tipo") = "VERIFICACAO_POTENCIA_MULTI"
        info("medida") = "Potencia ativa"
        info("equipamento") = "LT ARE/GUO C1"
        DefinirCriterioPotenciaAtiva info
        info("tag_gpe") = _
            "Abs(GPE.ARE.ARE.LT_GUO_C1.SC_MED.Measurements.P)" & _
            " And " & _
            "Abs(GPE.GUO.GUO.LT_ARE_C1.SC_MED.Measurements.SC_MED_P)"

        Set ExtrairInstrucao = info
        Exit Function
    End If

    ' ------------------------------------------------------------------------
    ' 02.07 | REGRA 7: PSD dos transformadores 1 a 3 por SE
    ' ------------------------------------------------------------------------
    Set re = NovoRegExp( _
        "\bPSD\s+Habilitado\b.*?" & _
        "\bTransformador\s+0?([123])\b" _
    )

    Set correspondencias = re.Execute(texto)

    If correspondencias.Count > 0 Then
        info("tipo") = "VERIFICACAO_DE_ESTADO"
        info("medida") = "PSD"
        info("equipamento") = _
            "Transformador " & correspondencias(0).SubMatches(0)
        If subestacaoLocal <> "" Then info("local") = "SE " & subestacaoLocal
        info("operador") = "="
        info("operador_check") = 3
        info("referencia_valor") = "1"
        info("referencia_estado") = "Habilitado"
        info("tag_gpe") = _
            ObterTagGPEPSD(correspondencias(0).SubMatches(0), subestacaoLocal)

        Set ExtrairInstrucao = info
        Exit Function
    End If

    ' ------------------------------------------------------------------------
    ' 02.08 | REGRA 8: faixa inclusiva e igualdade de TAP
    ' ------------------------------------------------------------------------
    Set re = NovoRegExp( _
        "^verificar\s+o\s+TAP\s+do\s+transformador\s+(\d{1,2})\s+" & _
        "entre\s+(?:a\s+posi..o\s+)?(\d{1,4})\s+e\s+(\d{1,4})\s*\.?$" _
    )
    Set correspondencias = re.Execute(texto)

    If correspondencias.Count > 0 Then
        info("tipo") = "VERIFICACAO_FAIXA_TAP"
        info("medida") = "Posicao do TAP"
        info("equipamento") = "Transformador " & correspondencias(0).SubMatches(0)
        info("referencia_valor") = CStr(CLng(correspondencias(0).SubMatches(1)))
        info("referencia_maxima") = CStr(CLng(correspondencias(0).SubMatches(2)))

        If CLng(info("referencia_valor")) <= CLng(info("referencia_maxima")) Then
            info("operador") = "="
            info("operador_check") = CodigoOperadorPowerDoc("=")
            info("tag_gpe") = ObterTagGPETAP( _
                correspondencias(0).SubMatches(0), subestacaoLocal)
        End If

        Set ExtrairInstrucao = info
        Exit Function
    End If

    Set re = NovoRegExp( _
        "^equalizar\s+a\s+tens.o\s+do\s+transformador\s+(\d{1,2})\s+" & _
        "com\s+o\s+transformador\s+(\d{1,2})\b.*?" & _
        "\bcomuta..o\s+de\s+TAP['’]?s?\s*\.?$" _
    )
    Set correspondencias = re.Execute(texto)

    If correspondencias.Count = 0 Then
        Set re = NovoRegExp( _
            "^verificar\s+se\s+a\s+posi..o\s+do\s+TAP\s+do\s+transformador\s+(\d{1,2})\s+" & _
            ".\s+igual\s+[aà]\s+do\s+transformador\s+(\d{1,2})\s*\.?$" _
        )
        Set correspondencias = re.Execute(texto)
    End If

    If correspondencias.Count = 0 Then
        Set re = NovoRegExp( _
            "^equalizar\s+o\s+TAP\s+do\s+transformador\s+(\d{1,2})\s+" & _
            "com\s+os?\s+transformador(?:es)?\s+(\d{1,2})(?:\s*(?:,|e)\s*(\d{1,2}))?(?:\s+[\s\S]*|\.{1,3})?$" _
        )
        Set correspondencias = re.Execute(texto)
    End If

    If correspondencias.Count > 0 Then
        ' Todas as redacoes de equalizacao comparam somente os TAPs.
        ' O terceiro transformador existe so na redacao "com os Transformadores X e Y".
        numeroTAP3 = ""
        If correspondencias(0).SubMatches.Count > 2 Then numeroTAP3 = correspondencias(0).SubMatches(2)

        info("tipo") = "VERIFICACAO_IGUALDADE_TAP"
        info("medida") = "Igualdade de posicao dos TAPs"
        info("equipamento") = "Transformadores " & correspondencias(0).SubMatches(0) & _
            " e " & correspondencias(0).SubMatches(1)
        If numeroTAP3 <> "" Then info("equipamento") = info("equipamento") & " e " & numeroTAP3

        tagTAP1 = ObterTagGPETAP(correspondencias(0).SubMatches(0), subestacaoLocal)
        tagTAP2 = ObterTagGPETAP(correspondencias(0).SubMatches(1), subestacaoLocal)
        tagTAP3 = ""
        If numeroTAP3 <> "" Then tagTAP3 = ObterTagGPETAP(numeroTAP3, subestacaoLocal)

        If tagTAP1 <> "" And tagTAP2 <> "" And tagTAP1 <> tagTAP2 And _
           (numeroTAP3 = "" Or (tagTAP3 <> "" And tagTAP3 <> tagTAP1 And tagTAP3 <> tagTAP2)) Then
            info("tag_gpe") = tagTAP1
            info("tag_gpe_secundaria") = tagTAP2
            If numeroTAP3 <> "" Then info("tag_gpe_secundaria") = tagTAP2 & " And " & tagTAP3
            info("operador") = "="
            info("operador_check") = CodigoOperadorPowerDoc("=")
            info("referencia_valor") = "1"
        End If

        Set ExtrairInstrucao = info
        Exit Function
    End If

    If subestacaoLocal = "IRN" Or subestacaoLocal = "UVN" Or subestacaoLocal = "CRN" Or _
       subestacaoLocal = "GUO" Or subestacaoLocal = "PGR" Then
        Set re = NovoRegExp( _
            "\bfluxo\s+de\s+pot.ncia\s+ativa\s+nos?\s+transformador(?:es)?\s+(0?[1-3])" & _
            "(?:\s*(?:,|e)\s*(0?[1-3]))?\b" _
        )
        Set correspondencias = re.Execute(texto)
        If correspondencias.Count > 0 Then
            numeroFluxo2 = correspondencias(0).SubMatches(1)
            info("tipo") = "VERIFICACAO_NUMERICA"
            info("medida") = "Potencia ativa"
            info("equipamento") = "Transformador " & correspondencias(0).SubMatches(0)
            info("local") = "SE " & subestacaoLocal
            DefinirCriterioPotenciaAtiva info
            info("tag_gpe") = ObterTagGPEPotenciaAtivaTransformador( _
                correspondencias(0).SubMatches(0), subestacaoLocal)

            ' Varios transformadores: todos precisam ter fluxo acima do criterio.
            If numeroFluxo2 <> "" Then
                tagFluxo2 = ObterTagGPEPotenciaAtivaTransformador(numeroFluxo2, subestacaoLocal)
                info("tipo") = "VERIFICACAO_POTENCIA_MULTI"
                info("equipamento") = "Transformadores " & _
                    correspondencias(0).SubMatches(0) & " e " & numeroFluxo2
                If info("tag_gpe") <> "" And tagFluxo2 <> "" And info("tag_gpe") <> tagFluxo2 Then
                    info("tag_gpe") = info("tag_gpe") & " And " & tagFluxo2
                Else
                    info("tag_gpe") = ""
                End If
            End If
            Set ExtrairInstrucao = info
            Exit Function
        End If
    End If

    ' Qualquer outro fluxo de potencia ativa mantem o criterio global (> 1 MW)
    ' e nao deve cair na comparacao generica; sem tag mapeado, fica sem check.
    Set re = NovoRegExp("\bfluxo\s+de\s+pot.ncia\s+ativa\b")
    If re.Execute(texto).Count > 0 Then
        info("tipo") = "VERIFICACAO_NUMERICA"
        info("medida") = "Potencia ativa"
        DefinirCriterioPotenciaAtiva info
        Set ExtrairInstrucao = info
        Exit Function
    End If

    ' ------------------------------------------------------------------------
    ' 02.09 | REGRA 9: comparacao numerica generica (por ultimo)
    ' ------------------------------------------------------------------------
    operador = ExtrairOperador(texto)

    If operador <> "" Then
        info("tipo") = "VERIFICACAO_NUMERICA"
        info("operador") = operador
        info("operador_check") = CodigoOperadorPowerDoc(operador)

        If InStr(1, LCase(texto), "tens", vbTextCompare) > 0 Then
            info("medida") = "Tensao"
        End If

        ExtrairReferenciaNumerica texto, info
        ExtrairBarraELocal texto, info

        info("equipamento") = NormalizarEquipamento( _
            info("equipamento"), _
            info("local"), _
            info("valor_nominal") _
        )

        info("tag_gpe") = ObterTagGPE( _
            info("equipamento"), _
            info("local"), _
            info("valor_nominal") _
        )

        Set ExtrairInstrucao = info
        Exit Function
    End If

    ' ------------------------------------------------------------------------
    ' 02.10 | Retorno final: preservar os dados acumulados pelas regras
    ' ------------------------------------------------------------------------
    Set ExtrairInstrucao = info
End Function


' ============================================================================
' 03 | EXTRACAO E UTILITARIOS COMPARTILHADOS
' Funcoes sem caminhos de tags.
' ============================================================================

Sub DefinirCriterioPotenciaAtiva(ByVal info)
    ' Regra global: todo "fluxo de potencia ativa" significa potencia > 1 MW,
    ' independentemente do texto da instrucao.
    info("operador") = ">"
    info("operador_check") = CodigoOperadorPowerDoc(">")
    info("referencia_valor") = "1"
    info("referencia_unidade") = "MW"
End Sub

Function ExtrairOperador(ByVal texto)

    texto = LCase(texto)

    If InStr(texto, "igual ou inferior a") > 0 Or _
       InStr(texto, "menor ou igual a") > 0 Then

        ExtrairOperador = "<="

    ElseIf InStr(texto, "igual ou superior a") > 0 Or _
           InStr(texto, "maior ou igual a") > 0 Then

        ExtrairOperador = ">="

    ElseIf InStr(texto, "superior a") > 0 Or _
           InStr(texto, "maior que") > 0 Then

        ExtrairOperador = ">"

    ElseIf InStr(texto, "inferior a") > 0 Or _
           InStr(texto, "menor que") > 0 Then

        ExtrairOperador = "<"

    ElseIf InStr(texto, "igual a") > 0 Then
        ExtrairOperador = "="

    Else
        ExtrairOperador = ""
    End If
End Function

Sub ExtrairReferenciaNumerica(ByVal texto, ByRef info)

    Dim re, correspondencias

    Set re = NovoRegExp( _
        "(?:igual\s+ou\s+inferior\s+a|menor\s+ou\s+igual\s+a|" & _
        "igual\s+ou\s+superior\s+a|maior\s+ou\s+igual\s+a|" & _
        "superior\s+a|maior\s+que|inferior\s+a|menor\s+que|igual\s+a)" & _
        "\s*([0-9]+(?:[\.,][0-9]+)?)\s*([A-Za-z]+)" _
    )

    Set correspondencias = re.Execute(texto)

    If correspondencias.Count > 0 Then
        info("referencia_valor") = correspondencias(0).SubMatches(0)
        info("referencia_unidade") = correspondencias(0).SubMatches(1)
    End If
End Sub

Sub ExtrairBarraELocal(ByVal texto, ByRef info)

    Dim re, correspondencias

    Set re = NovoRegExp( _
        "\bbarra\s+([A-Za-z0-9_-]+)" & _
        "(?:\s+de\s+([0-9]+(?:[\.,][0-9]+)?\s*[A-Za-z]+))?" _
    )

    Set correspondencias = re.Execute(texto)

    If correspondencias.Count > 0 Then
        info("equipamento") = "Barra " & correspondencias(0).SubMatches(0)
        info("valor_nominal") = correspondencias(0).SubMatches(1)
    End If

    Set re = NovoRegExp("\b(?:da|de)\s+SE\s+(.+)$")
    Set correspondencias = re.Execute(texto)

    If correspondencias.Count > 0 Then
        info("local") = "SE " & Trim(correspondencias(0).SubMatches(0))
    End If
End Sub

Function ObterSubestacaoTela(ByVal tela)
    Dim legenda, resultado

    On Error Resume Next
    legenda = tela.Caption
    On Error GoTo 0
    resultado = ObterSubestacaoLegenda(legenda)

    If resultado = "" Then
        ' O titulo configurado por SetFrameOptions pode estar no frame.
        On Error Resume Next
        legenda = Application.GetFrame("POP.SYS.pop_17_Power_Doc").Caption
        On Error GoTo 0
        resultado = ObterSubestacaoLegenda(legenda)
    End If

    ObterSubestacaoTela = resultado
End Function

Function ObterSubestacaoLegenda(ByVal legenda)
    Dim re, correspondencias

    ObterSubestacaoLegenda = ""
    If IsNull(legenda) Then Exit Function
    Set re = NovoRegExp("^\s*([A-Z]{3})\s*-\s*SE\s*$")
    Set correspondencias = re.Execute(CStr(legenda))
    If correspondencias.Count > 0 Then
        ObterSubestacaoLegenda = UCase(correspondencias(0).SubMatches(0))
    Else
        ObterSubestacaoLegenda = NormalizarSiglaSubestacao(legenda)
    End If
End Function

Function ObterSubestacaoDocumento(ByVal docIdPowerDoc)
    Dim re, correspondencias

    ObterSubestacaoDocumento = ""
    Set re = NovoRegExp("^IT-OP-([A-Z]{3})-")
    Set correspondencias = re.Execute(Trim(docIdPowerDoc))
    If correspondencias.Count > 0 Then
        ObterSubestacaoDocumento = UCase(correspondencias(0).SubMatches(0))
    End If
End Function

Function ResolverSubestacaoLocal(ByVal subestacaoTela, ByVal subestacaoDocumento)
    ResolverSubestacaoLocal = ""
    If subestacaoTela = "" Then
        ResolverSubestacaoLocal = subestacaoDocumento
    ElseIf subestacaoDocumento = "" Or subestacaoTela = subestacaoDocumento Then
        ResolverSubestacaoLocal = subestacaoTela
    End If
End Function

Function NormalizarSiglaSubestacao(ByVal subestacao)

    subestacao = UCase(Trim(subestacao))
    If Left(subestacao, 3) = "SE " Then subestacao = Trim(Mid(subestacao, 4))

    Select Case subestacao
        Case "IVP", "IVAIPORA", "IVAIPORÃ"
            NormalizarSiglaSubestacao = "IVP"

        Case "PGR", "PONTA GROSSA"
            NormalizarSiglaSubestacao = "PGR"

        Case "PGS"
            NormalizarSiglaSubestacao = "PGS"

        Case "SMS"
            NormalizarSiglaSubestacao = "SMS"

        Case "IRN", "IRATI NORTE"
            NormalizarSiglaSubestacao = "IRN"

        Case "BTA", "BATEIAS"
            NormalizarSiglaSubestacao = "BTA"

        Case "CRN", "CASTRO NORTE"
            NormalizarSiglaSubestacao = "CRN"

        Case "GUO", "GUARAPUAVA OESTE"
            NormalizarSiglaSubestacao = "GUO"

        Case "ARE", "AREIA"
            NormalizarSiglaSubestacao = "ARE"

        Case "UVN", "UNIÃO DA VITÓRIA NORTE", "UNIÃO DA VITÓRIA", "UNIÃO DE VITÓRIA NORTE", "UNIÃO DE VITÓRIA", _
             "UNIAO DA VITORIA NORTE", "UNIAO DA VITORIA", "UNIAO DE VITORIA NORTE", "UNIAO DE VITORIA"
            NormalizarSiglaSubestacao = "UVN"

        Case Else
            NormalizarSiglaSubestacao = ""
    End Select
End Function

Function NormalizarEquipamento(ByVal equipamento, ByVal local, ByVal valorNominal)

    Dim chave

    chave = UCase( _
        Trim(local) & "|" & _
        Replace(Trim(valorNominal), " ", "") & "|" & _
        Trim(equipamento) _
    )

    Select Case chave
        Case "SE PONTA GROSSA|230KV|BARRA A"
            NormalizarEquipamento = "Barra BR07BA"

        Case "SE PONTA GROSSA|230KV|BARRA B"
            NormalizarEquipamento = "Barra BR07BB"

        Case Else
            NormalizarEquipamento = equipamento
    End Select
End Function

Function CodigoOperadorPowerDoc(ByVal operador)

    Select Case Trim(operador)
        Case ">"
            CodigoOperadorPowerDoc = 1

        Case ">="
            CodigoOperadorPowerDoc = 2

        Case "="
            CodigoOperadorPowerDoc = 3

        Case "<="
            CodigoOperadorPowerDoc = 4

        Case "<"
            CodigoOperadorPowerDoc = 5

        Case Else
            CodigoOperadorPowerDoc = 0
    End Select
End Function

Function NovoRegExp(ByVal padrao)

    Dim re

    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = padrao
    re.Global = False
    re.IgnoreCase = True

    Set NovoRegExp = re
End Function


' ============================================================================
' 04.01 | MAPEAMENTOS: DISJUNTORES
' Agrupados por SE e por numeros compartilhados; Else originais preservados.
' ============================================================================

Function ObterTagGPEDisjuntor(ByVal numeroDisjuntor, ByVal subestacao)

    ' UVN e IRN nao podem usar os retornos legados de outras SEs.
    If subestacao = "UVN" Then
        ObterTagGPEDisjuntor = ""
        Select Case CStr(numeroDisjuntor)
            Case "712"
                ObterTagGPEDisjuntor = "GPE.UVN.UVN.TF_01.DJ712.Measurements.PosicaoDisjuntor"
            Case "542"
                ObterTagGPEDisjuntor = "GPE.UVN.UVN.TF_01.DJ542.Measurements.PosicaoDisjuntor"
            Case "752"
                ObterTagGPEDisjuntor = "GPE.UVN.UVN.TF_02.DJ752.Measurements.PosicaoDisjuntor"
            Case "582"
                ObterTagGPEDisjuntor = "GPE.UVN.UVN.TF_02.DJ582.Measurements.PosicaoDisjuntor"
            Case "722"
                ObterTagGPEDisjuntor = "GPE.UVN.UVN.LT_ARE.DJ722.Measurements.PosicaoDisjuntor"
            Case "762"
                ObterTagGPEDisjuntor = "GPE.UVN.UVN.LT_SMS.DJ762.Measurements.PosicaoDisjuntor"
        End Select
        Exit Function
    End If

    If subestacao = "ARE" Then
        ObterTagGPEDisjuntor = ""
        Select Case CStr(numeroDisjuntor)
            Case "832"
                ObterTagGPEDisjuntor = "GPE.ARE.ARE.LT_UVN.DJ832.Measurements.PosicaoDisjuntor"
            Case "812"
                ObterTagGPEDisjuntor = "GPE.ARE.ARE.LT_GUO_C2.DJ812.Measurements.PosicaoDisjuntor"
        End Select
        Exit Function
    End If

    If UCase(subestacao) = "CRN" Then
        ObterTagGPEDisjuntor = ""
        Select Case CStr(numeroDisjuntor)
            Case "712"
                ObterTagGPEDisjuntor = "GPE.CRN.CRN.TF_01.DJ712.Measurements.PosicaoDisjuntor"
            Case "542"
                ObterTagGPEDisjuntor = "GPE.CRN.CRN.TF_01.DJ542.Measurements.PosicaoDisjuntor"
            Case "742"
                ObterTagGPEDisjuntor = "GPE.CRN.CRN.TF_02.DJ742.Measurements.PosicaoDisjuntor"
            Case "582"
                ObterTagGPEDisjuntor = "GPE.CRN.CRN.TF_02.DJ582.Measurements.PosicaoDisjuntor"
        End Select
        Exit Function
    End If

    If UCase(subestacao) = "GUO" Then
        ObterTagGPEDisjuntor = ""
        Select Case CStr(numeroDisjuntor)
            Case "712"
                ObterTagGPEDisjuntor = "GPE.GUO.GUO.TF_01.DJ712.Measurements.PosicaoDisjuntor"
            Case "722"
                ObterTagGPEDisjuntor = "GPE.GUO.GUO.RE_01.DJ722.Measurements.PosicaoDisjuntor"
            Case "732"
                ObterTagGPEDisjuntor = "GPE.GUO.GUO.TF_02.DJ732.Measurements.PosicaoDisjuntor"
            Case "742"
                ObterTagGPEDisjuntor = "GPE.GUO.GUO.LT_ARE_C2.DJ742.Measurements.PosicaoDisjuntor"
            Case "772"
                ObterTagGPEDisjuntor = "GPE.GUO.GUO.TF_03.DJ772.Measurements.PosicaoDisjuntor"
            Case "512"
                ObterTagGPEDisjuntor = "GPE.GUO.GUO.LT_VCA_C2.DJ512.Measurements.PosicaoDisjuntor"
            Case "522"
                ObterTagGPEDisjuntor = "GPE.GUO.GUO.TF_01.DJ522.Measurements.PosicaoDisjuntor"
            Case "532"
                ObterTagGPEDisjuntor = "GPE.GUO.GUO.LT_VCA_C1.DJ532.Measurements.PosicaoDisjuntor"
            Case "552"
                ObterTagGPEDisjuntor = "GPE.GUO.GUO.LT_GVA_C1.DJ552.Measurements.PosicaoDisjuntor"
            Case "562"
                ObterTagGPEDisjuntor = "GPE.GUO.GUO.TF_02.DJ562.Measurements.PosicaoDisjuntor"
            Case "572"
                ObterTagGPEDisjuntor = "GPE.GUO.GUO.LT_GVA_C2.DJ572.Measurements.PosicaoDisjuntor"
            Case "582"
                ObterTagGPEDisjuntor = "GPE.GUO.GUO.LT_SCL.DJ582.Measurements.PosicaoDisjuntor"
            Case "592"
                ObterTagGPEDisjuntor = "GPE.GUO.GUO.TF_03.DJ592.Measurements.PosicaoDisjuntor"
        End Select
        Exit Function
    End If

    If UCase(subestacao) = "IRN" Then
        ObterTagGPEDisjuntor = ""
        Select Case CStr(numeroDisjuntor)
            Case "712"
                ObterTagGPEDisjuntor = "GPE.IRN.IRN.TF_01.DJ712.Measurements.PosicaoDisjuntor"
            Case "532"
                ObterTagGPEDisjuntor = "GPE.IRN.IRN.TF_01.DJ532.Measurements.PosicaoDisjuntor"
            Case "752"
                ObterTagGPEDisjuntor = "GPE.IRN.IRN.TF_02.DJ752.Measurements.PosicaoDisjuntor"
            Case "572"
                ObterTagGPEDisjuntor = "GPE.IRN.IRN.TF_02.DJ572.Measurements.PosicaoDisjuntor"
            Case "762"
                ObterTagGPEDisjuntor = "GPE.IRN.IRN.LT_PGR_C2.DJ762.Measurements.PosicaoDisjuntor"
        End Select
        Exit Function
    End If

    Select Case CStr(numeroDisjuntor)
        ' 04.01.a | IVP: retorno fixo no codigo atual

        Case "1070"
            ObterTagGPEDisjuntor = _
                "GPE.IVP.IVP.DJC_04.DJ1070.Measurements.PosicaoDisjuntor"

        ' 04.01.b | PGR: retorno fixo no codigo atual

        Case "1060"
            ObterTagGPEDisjuntor = _
                "GPE.PGR.PGR.DJC_03.DJ1060.Measurements.PosicaoDisjuntor"

        Case "1072"
            ObterTagGPEDisjuntor = _
                "GPE.PGR.PGR.LT_IVP_C2.DJ1072.Measurements.PosicaoDisjuntor"

        Case "732"
            ObterTagGPEDisjuntor = _
                "GPE.PGR.PGR.TF_01.DJ732.Measurements.PosicaoDisjuntor"

        Case "1082"
            ObterTagGPEDisjuntor = _
                "GPE.PGR.PGR.TF_02.DJ1082.Measurements.PosicaoDisjuntor"

        Case "1080"
            ObterTagGPEDisjuntor = _
                "GPE.PGR.PGR.DJC_04.DJ1080.Measurements.PosicaoDisjuntor"

        Case "792"
            ObterTagGPEDisjuntor = _
                "GPE.PGR.PGR.TF_03.DJ792.Measurements.PosicaoDisjuntor"

        Case "752"
            ObterTagGPEDisjuntor = _
                "GPE.PGR.PGR.LT_PGS.DJ752.Measurements.PosicaoDisjuntor"

        Case "742"
            ObterTagGPEDisjuntor = _
                "GPE.PGR.PGR.LT_SMS.DJ742.Measurements.PosicaoDisjuntor"

        ' 04.01.c | PGR: retorno condicionado a subestacao

        Case "722"
            If UCase(subestacao) = "PGR" Then
                ObterTagGPEDisjuntor = _
                    "GPE.PGR.PGR.LT_IRN_C2.DJ722.Measurements.PosicaoDisjuntor"
            Else
                ObterTagGPEDisjuntor = ""
            End If

        ' 04.01.d | PGS: retorno fixo no codigo atual

        Case "52-158"
            ObterTagGPEDisjuntor = _
                "GPE.PGS.PGS.LT_PGR.DJ52_158.Measurements.PosicaoDisjuntor"

        ' 04.01.e | SMS: retorno fixo no codigo atual

        Case "52-126"
            ObterTagGPEDisjuntor = _
                "GPE.SMS.SMS.LT_PGR.DJ52_126.Measurements.PosicaoDisjuntor"

        Case "52-120"
            If subestacao = "SMS" Then
                ObterTagGPEDisjuntor = _
                    "GPE.SMS.SMS.LT_UVN.DJ52_120.Measurements.PosicaoDisjuntor"
            End If

        ' 04.01.f | IVP/PGR: mesmo numero, selecao pela SE

        Case "1052"
            If UCase(subestacao) = "PGR" Then
                ObterTagGPEDisjuntor = _
                    "GPE.PGR.PGR.LT_IVP_C1.DJ1052.Measurements.PosicaoDisjuntor"
            Else
                ObterTagGPEDisjuntor = _
                    "GPE.IVP.IVP.LT_STIV_C3.DJ1052.Measurements.PosicaoDisjuntor"
            End If

        Case "1062"
            If UCase(subestacao) = "IVP" Then
                ObterTagGPEDisjuntor = _
                    "GPE.IVP.IVP.LT_PGR_C1.DJ1062.Measurements.PosicaoDisjuntor"
            Else
                ObterTagGPEDisjuntor = _
                    "GPE.PGR.PGR.TF_01.DJ1062.Measurements.PosicaoDisjuntor"
            End If

        Case "1112"
            If UCase(subestacao) = "IVP" Then
                ObterTagGPEDisjuntor = _
                    "GPE.IVP.IVP.LT_PGR_C2.DJ1112.Measurements.PosicaoDisjuntor"
            Else
                ObterTagGPEDisjuntor = _
                    "GPE.PGR.PGR.TF_03.DJ1112.Measurements.PosicaoDisjuntor"
            End If

        Case "1110"
            If UCase(subestacao) = "IVP" Then
                ObterTagGPEDisjuntor = _
                    "GPE.IVP.IVP.DJC_06.DJ1110.Measurements.PosicaoDisjuntor"
            Else
                ObterTagGPEDisjuntor = _
                    "GPE.PGR.PGR.DJC_05.DJ1110.Measurements.PosicaoDisjuntor"
            End If

        ' 04.01.g | PGR: IRN ja tratado acima

        Case "762"
            ObterTagGPEDisjuntor = _
                "GPE.PGR.PGR.TF_02.DJ762.Measurements.PosicaoDisjuntor"

        ' 04.01.h | LT BTA/PGR: exigir a SE correspondente

        Case "1022"
            If subestacao = "PGR" Then
                ObterTagGPEDisjuntor = _
                    "GPE.PGR.PGR.LT_BTA_C1.DJ1022.Measurements.PosicaoDisjuntor"
            End If

        Case "1020"
            If subestacao = "PGR" Then
                ObterTagGPEDisjuntor = _
                    "GPE.PGR.PGR.DJC_01.DJ1020.Measurements.PosicaoDisjuntor"
            End If

        Case "1042"
            If subestacao = "PGR" Then
                ObterTagGPEDisjuntor = _
                    "GPE.PGR.PGR.LT_BTA_C2.DJ1042.Measurements.PosicaoDisjuntor"
            End If

        Case "1040"
            If subestacao = "PGR" Then
                ObterTagGPEDisjuntor = _
                    "GPE.PGR.PGR.DJC_02.DJ1040.Measurements.PosicaoDisjuntor"
            End If

        Case "52-216"
            If subestacao = "BTA" Then
                ObterTagGPEDisjuntor = _
                    "GPE.BTA.BTA.LT_PGR_C1.DJ52_216.Measurements.PosicaoDisjuntor"
            End If

        Case "52-220"
            If subestacao = "BTA" Then
                ObterTagGPEDisjuntor = _
                    "GPE.BTA.BTA.DJC_01.DJ52_220.Measurements.PosicaoDisjuntor"
            End If

        Case "52-224"
            If subestacao = "BTA" Then
                ObterTagGPEDisjuntor = _
                    "GPE.BTA.BTA.LT_PGR_C2.DJ52_224.Measurements.PosicaoDisjuntor"
            End If

        Case "52-228"
            If subestacao = "BTA" Then
                ObterTagGPEDisjuntor = _
                    "GPE.BTA.BTA.DJC_02.DJ52_228.Measurements.PosicaoDisjuntor"
            End If

        ' 04.01.i | Numero nao mapeado

        Case Else
            ObterTagGPEDisjuntor = ""
    End Select
End Function


' ============================================================================
' 04.02 | LEITURAS: POTENCIA ATIVA E RELIGAMENTO TRIPOLAR (IVP/BTA)
' ============================================================================

Function ObterTagGPEPotenciaAtiva(ByVal circuito, ByVal linhaBTA)

    If linhaBTA Then
        ObterTagGPEPotenciaAtiva = ""
        If circuito = "C1" Then
            ObterTagGPEPotenciaAtiva = _
                "Abs(GPE.BTA.BTA.LT_PGR_C1.SC_MED.Measurements.P)"
        ElseIf circuito = "C2" Then
            ObterTagGPEPotenciaAtiva = _
                "Abs(GPE.BTA.BTA.LT_PGR_C2.SC_MED.Measurements.P)"
        End If
        Exit Function
    End If

    Select Case UCase(Trim(circuito))
        Case "C1"
            ObterTagGPEPotenciaAtiva = _
                "Abs(GPE.IVP.IVP.LT_PGR_C1.SC_MED.Measurements.P)"

        Case "C2"
            ObterTagGPEPotenciaAtiva = _
                "Abs(GPE.IVP.IVP.LT_PGR_C2.SC_MED.Measurements.P)"

        Case Else
            ObterTagGPEPotenciaAtiva = ""
    End Select
End Function

Function ObterTagGPEReligamentoTripolar(ByVal circuito, ByVal linhaBTA)

    If linhaBTA Then
        If circuito = "C1" Then
            ObterTagGPEReligamentoTripolar = _
                "GPE.BTA.BTA.LT_PGR_C1.PT_UCD.Protections.[79].Measurements.HB" & _
                " And " & _
                "GPE.PGR.PGR.LT_BTA_C1.PT_UCD.Protections.[79].Measurements.HB"
        ElseIf circuito = "C2" Then
            ObterTagGPEReligamentoTripolar = _
                "GPE.BTA.BTA.LT_PGR_C2.PT_UCD.Protections.[79].Measurements.HB" & _
                " And " & _
                "GPE.PGR.PGR.LT_BTA_C2.PT_UCD.Protections.[79].Measurements.HB"
        Else
            ObterTagGPEReligamentoTripolar = ""
        End If
        Exit Function
    End If

    Select Case UCase(Trim(circuito))
        Case "C1"
            ObterTagGPEReligamentoTripolar = _
                "GPE.IVP.IVP.LT_PGR_C1.PT_LT.Protections.[79].Measurements.TRI"

        Case "C2"
            ObterTagGPEReligamentoTripolar = _
                "GPE.IVP.IVP.LT_PGR_C2.PT_LT.Protections.[79].Measurements.TRI"

        Case Else
            ObterTagGPEReligamentoTripolar = ""
    End Select
End Function

Function ObterTagGPEReligamentoTripolarUVN(ByVal linha)
    Dim chave
    chave = UCase(Replace(Replace(Replace(Replace(linha, " ", ""), "/", ""), "–", ""), "-", ""))

    Select Case chave
        Case "UVNSMS", "SMSUVN"
            ObterTagGPEReligamentoTripolarUVN = _
                "GPE.SMS.SMS.LT_UVN.PT_UCD.Protections.[79].Measurements.HB" & _
                " And " & _
                "GPE.UVN.UVN.LT_SMS.PT_UCD.Protections.[79].Measurements.HB"
        Case "AREUVN", "UVNARE"
            ObterTagGPEReligamentoTripolarUVN = _
                "GPE.UVN.UVN.LT_ARE.PT_UCD.Protections.[79].Measurements.HB" & _
                " And " & _
                "GPE.ARE.ARE.LT_UVN.PT_UCD.Protections.[79].Measurements.HB"
        Case Else
            ObterTagGPEReligamentoTripolarUVN = ""
    End Select
End Function


' ============================================================================
' 04.03 | LEITURAS: PSD (PGR/UVN/IRN) E DIFERENCA ANGULAR (PGR/BTA)
' ============================================================================

Function ObterTagGPEPSD(ByVal numeroTransformador, ByVal subestacao)

    ObterTagGPEPSD = ""
    If subestacao = "UVN" Then
        Select Case CStr(numeroTransformador)
            Case "1", "01"
                ObterTagGPEPSD = "GPE.UVN.UVN.TF_01.SC_UCD_AT.Measurements.SCR_AUX_HB"
            Case "2", "02"
                ObterTagGPEPSD = "GPE.UVN.UVN.TF_02.SC_UCD_AT.Measurements.SCR_AUX_HB"
        End Select
        Exit Function
    End If
    If subestacao = "CRN" Then
        Select Case CStr(numeroTransformador)
            Case "1", "01"
                ObterTagGPEPSD = "GPE.CRN.CRN.TF_01.SC_UCD_AT.Measurements.SCR_AUX_HB"
            Case "2", "02"
                ObterTagGPEPSD = "GPE.CRN.CRN.TF_02.SC_UCD_AT.Measurements.SCR_AUX_HB"
        End Select
        Exit Function
    End If
    If subestacao = "GUO" Then
        Select Case CStr(numeroTransformador)
            Case "1", "01"
                ObterTagGPEPSD = "GPE.GUO.GUO.TF_01.SC_UCD_AT.Measurements.SCR_AUX_HB"
            Case "2", "02"
                ObterTagGPEPSD = "GPE.GUO.GUO.TF_02.SC_UCD_AT.Measurements.SCR_AUX_HB"
            Case "3", "03"
                ObterTagGPEPSD = "GPE.GUO.GUO.TF_03.SC_UCD_AT.Measurements.SCR_AUX_HB"
        End Select
        Exit Function
    End If
    If subestacao = "IRN" Then
        Select Case CStr(numeroTransformador)
            Case "1", "01"
                ObterTagGPEPSD = "GPE.IRN.IRN.TF_01.SC_UCD_AT.Measurements.SCR_AUX_HB"
            Case "2", "02"
                ObterTagGPEPSD = "GPE.IRN.IRN.TF_02.SC_UCD_AT.Measurements.SCR_AUX_HB"
        End Select
        Exit Function
    End If
    If subestacao <> "PGR" Then Exit Function

    Select Case CStr(numeroTransformador)
        Case "1"
            ObterTagGPEPSD = _
                "GPE.PGR.PGR.TF_01.SC_UCD_AT.Measurements.SCR_AUX_HB"

        Case "2"
            ObterTagGPEPSD = _
                "GPE.PGR.PGR.TF_02.SC_UCD_AT.Measurements.SCR_AUX_HB"

        Case "3"
            ObterTagGPEPSD = _
                "GPE.PGR.PGR.TF_03.SC_UCD_AT.Measurements.SCR_AUX_HB"

        Case Else
            ObterTagGPEPSD = ""
    End Select
End Function

Function ObterTagGPEDiferencaAngular(ByVal circuito, ByVal subestacao, ByVal linhaBTA)

    ObterTagGPEDiferencaAngular = ""
    If linhaBTA Then
        If subestacao = "BTA" And circuito = "C1" Then
            ObterTagGPEDiferencaAngular = _
                "Abs(GPE.BTA.BTA.LT_PGR_C1.SC_MED.Measurements.SC_MED_DIF_ANG)"
        ElseIf subestacao = "BTA" And circuito = "C2" Then
            ObterTagGPEDiferencaAngular = _
                "Abs(GPE.BTA.BTA.LT_PGR_C2.SC_MED.Measurements.SC_MED_DIF_ANG)"
        End If
        Exit Function
    End If

    If subestacao <> "PGR" Then Exit Function

    Select Case UCase(Trim(circuito))
        Case "C1"
            ObterTagGPEDiferencaAngular = _
                "GPE.PGR.PGR.LT_IVP_C1.SC_MED.Measurements.SC_MED_DIF_ANG"

        Case "C2"
            ObterTagGPEDiferencaAngular = _
                "GPE.PGR.PGR.LT_IVP_C2.SC_MED.Measurements.SC_MED_DIF_ANG"

        Case Else
            ObterTagGPEDiferencaAngular = ""
    End Select
End Function


' ============================================================================
' 04.04 | LEITURAS: POTENCIA ATIVA DA LT IRN/PGR E DE TRANSFORMADORES
' ============================================================================

Function ObterTagGPEPotenciaAtivaIRN(ByVal circuito)

    If UCase(Trim(circuito)) = "C1" Then
        ObterTagGPEPotenciaAtivaIRN = _
            "Abs(GPE.IRN.IRN.LT_PGR_C1.SC_MED.Measurements.SC_MED_P)"
    Else
        ObterTagGPEPotenciaAtivaIRN = ""
    End If
End Function

Function ObterTagGPEPotenciaAtivaTransformador(ByVal numeroTransformador, ByVal subestacao)
    ObterTagGPEPotenciaAtivaTransformador = ""

    If subestacao = "PGR" Then
        Select Case CStr(numeroTransformador)
            Case "1", "01"
                ObterTagGPEPotenciaAtivaTransformador = _
                    "Abs(GPE.PGR.PGR.TF_01.MED_AT.Measurements.AT_P)"
            Case "2", "02"
                ObterTagGPEPotenciaAtivaTransformador = _
                    "Abs(GPE.PGR.PGR.TF_02.MED_AT.Measurements.AT_P)"
            Case "3", "03"
                ObterTagGPEPotenciaAtivaTransformador = _
                    "Abs(GPE.PGR.PGR.TF_03.MED_AT.Measurements.AT_P)"
        End Select
        Exit Function
    End If

    If subestacao = "GUO" Then
        Select Case CStr(numeroTransformador)
            Case "1", "01"
                ObterTagGPEPotenciaAtivaTransformador = _
                    "Abs(GPE.GUO.GUO.TF_01.SC_MED_AT.Measurements.SC_MED_AT_P)"
            Case "2", "02"
                ObterTagGPEPotenciaAtivaTransformador = _
                    "Abs(GPE.GUO.GUO.TF_02.SC_MED_AT.Measurements.SC_MED_AT_P)"
            Case "3", "03"
                ObterTagGPEPotenciaAtivaTransformador = _
                    "Abs(GPE.GUO.GUO.TF_03.SC_MED_AT.Measurements.SC_MED_AT_P)"
        End Select
        Exit Function
    End If

    Select Case CStr(numeroTransformador)
        Case "1", "01"
            If subestacao = "IRN" Then
                ObterTagGPEPotenciaAtivaTransformador = _
                    "Abs(GPE.IRN.IRN.TF_01.SC_MED_AT.Measurements.SC_MED_AT_P)"
            ElseIf subestacao = "CRN" Then
                ObterTagGPEPotenciaAtivaTransformador = _
                    "Abs(GPE.CRN.CRN.TF_01.SC_MED_AT.Measurements.SC_MED_AT_P)"
            ElseIf subestacao = "UVN" Then
                ObterTagGPEPotenciaAtivaTransformador = _
                    "Abs(GPE.UVN.UVN.TF_01.MED_AT.Measurements.AT_P)"
            End If
        Case "2", "02"
            Select Case subestacao
                Case "IRN"
                    ObterTagGPEPotenciaAtivaTransformador = _
                        "Abs(GPE.IRN.IRN.TF_02.SC_MED_AT.Measurements.SC_MED_AT_P)"
                Case "CRN"
                    ObterTagGPEPotenciaAtivaTransformador = _
                        "Abs(GPE.CRN.CRN.TF_02.SC_MED_AT.Measurements.SC_MED_AT_P)"
                Case "UVN"
                    ObterTagGPEPotenciaAtivaTransformador = _
                        "Abs(GPE.UVN.UVN.TF_02.MED_AT.Measurements.AT_P)"
            End Select
    End Select
End Function


' ============================================================================
' 04.05 | LEITURAS COMPARTILHADAS: TENSAO
' Subgrupos internos: IVP, IRN, PGR, BTA e UVN.
' ============================================================================

Function ObterTagGPE(ByVal equipamento, ByVal local, ByVal valorNominal)

    ' ------------------------------------------------------------------------
    ' 04.05.a | IVP: tensao nominal 525 kV e barras BR10BA/BR10BB
    ' ------------------------------------------------------------------------
    If InStr(UCase(local), "IVAIPOR") > 0 And _
       UCase(Replace(Trim(valorNominal), " ", "")) = "525KV" Then

        Select Case UCase(Trim(equipamento))
            Case "BARRA BR10BA"
                ObterTagGPE = "GPE.IVP.IVP.BR10BA.Terminal1.V_FBC"

            Case "BARRA BR10BB"
                ObterTagGPE = "GPE.IVP.IVP.BR10BB.Terminal1.V_FBC"

            Case Else
                ObterTagGPE = ""
        End Select

        Exit Function
    End If

    ' ------------------------------------------------------------------------
    ' 04.05.b | IRN: barras BR07BA/BR07BB
    ' ------------------------------------------------------------------------
    If InStr(UCase(local), "IRATI NORTE") > 0 Or _
       InStr(UCase(local), "SE IRN") > 0 Then

        Select Case UCase(Trim(equipamento))
            Case "BARRA BR07BA"
                ObterTagGPE = "GPE.IRN.IRN.BR07BA.Terminal1.V_FB"

            Case "BARRA BR07BB"
                ObterTagGPE = "GPE.IRN.IRN.BR07BB.Terminal1.V_FB"

            Case Else
                ObterTagGPE = ""
        End Select

        Exit Function
    End If

    ' ------------------------------------------------------------------------
    ' 04.05.c | PGR: barras BR07BA/BR07BB/BR10BA/BR10BB
    ' ------------------------------------------------------------------------
    If InStr(UCase(local), "PONTA GROSSA") > 0 Then

        Select Case UCase(Trim(equipamento))
            Case "BARRA BR07BA"
                ObterTagGPE = "GPE.PGR.PGR.BR07BA.Terminal1.V_FB"

            Case "BARRA BR07BB"
                ObterTagGPE = "GPE.PGR.PGR.BR07BB.Terminal1.V_FB"

            Case "BARRA BR10BA"
                ObterTagGPE = "GPE.PGR.PGR.BR10BA.Terminal1.V_FB"

            Case "BARRA BR10BB"
                ObterTagGPE = "GPE.PGR.PGR.BR10BB.Terminal1.V_FB"

            Case Else
                ObterTagGPE = ""
        End Select

        Exit Function
    End If

    ' 04.05.d | BTA: barras BR10BA/BR10BB
    If UCase(Trim(local)) = "SE BATEIAS" Or UCase(Trim(local)) = "SE BTA" Then
        Select Case UCase(Trim(equipamento))
            Case "BARRA BR10BA"
                ObterTagGPE = "GPE.BTA.BTA.BR10BA.Terminal1.V_FBC"

            Case "BARRA BR10BB"
                ObterTagGPE = "GPE.BTA.BTA.BR10BB.Terminal1.V_FBC"

            Case Else
                ObterTagGPE = ""
        End Select
        Exit Function
    End If

    If InStr(UCase(local), "CASTRO NORTE") > 0 Or UCase(Trim(local)) = "SE CRN" Then
        Select Case UCase(Trim(equipamento))
            Case "BARRA BR07BA"
                ObterTagGPE = "GPE.CRN.CRN.BR07BA.Terminal1.V_FB"

            Case "BARRA BR07BB"
                ObterTagGPE = "GPE.CRN.CRN.BR07BB.Terminal1.V_FB"

            Case Else
                ObterTagGPE = ""
        End Select
        Exit Function
    End If

    If NormalizarSiglaSubestacao(local) = "GUO" Then
        Select Case UCase(Trim(equipamento))
            Case "BARRA BR07BA"
                ObterTagGPE = "GPE.GUO.GUO.BR07BA.Terminal1.V_FB"
            Case "BARRA BR07BB"
                ObterTagGPE = "GPE.GUO.GUO.BR07BB.Terminal1.V_FB"
            Case Else
                ObterTagGPE = ""
        End Select
        Exit Function
    End If

    If NormalizarSiglaSubestacao(local) = "ARE" Then
        If UCase(Replace(Trim(valorNominal), " ", "")) = "230KV" Then
            Select Case UCase(Trim(equipamento))
                Case "BARRA BR07BP"
                    ObterTagGPE = "GPE.ARE.ARE.BR07BP.Terminal1.V_FBC"
                    Exit Function
                Case "BARRA BR07BPT", "BARRA BR07BT"
                    ObterTagGPE = "GPE.ARE.ARE.BR07BPT.Terminal1.V_FBC"
                    Exit Function
            End Select
        End If
    End If

    If NormalizarSiglaSubestacao(local) = "UVN" Then
        If UCase(Replace(Trim(valorNominal), " ", "")) = "230KV" Then
            Select Case UCase(Trim(equipamento))
                Case "BARRA BR07BA"
                    ObterTagGPE = "GPE.UVN.UVN.BR07BA.Terminal1.V_FBC"
                    Exit Function
                Case "BARRA BR07BB"
                    ObterTagGPE = "GPE.UVN.UVN.BR07BB.Terminal1.V_FBC"
                    Exit Function
            End Select
        End If
    End If

    ObterTagGPE = ""
End Function


' ============================================================================
' 04.06 | LEITURAS COMPARTILHADAS: N-1
' Reconhecimento da subestacao preservado; em PGR, selecionar BR07/BR10.
' ============================================================================

Function ObterTagCLCN1(ByVal local, ByVal equipamento, ByVal incluiTrafos, ByVal ltOuTr)

    ' ------------------------------------------------------------------------
    ' 04.06 | N-1: ordem de reconhecimento IVP -> IRN -> PGR -> UVN
    ' ------------------------------------------------------------------------
    If InStr(UCase(local), "IVAIPOR") > 0 Then
        ObterTagCLCN1 = "CLC.IVP.CLC.IVP.N1.BR10.N1_Atendido"

    ElseIf InStr(UCase(local), "IRATI NORTE") > 0 Or _
           InStr(UCase(local), "SE IRN") > 0 Then
        ObterTagCLCN1 = "CLC.IRN.CLC.IRN.N1.BR07.N1_Atendido"

    ElseIf InStr(UCase(local), "CASTRO NORTE") > 0 Or _
           InStr(UCase(local), "SE CRN") > 0 Then
        ' CRN nao possui N-1 de LTs; usa sempre _Trafos.
        ObterTagCLCN1 = "CLC.CRN.CLC.CRN.N1.BR07.N1_Atendido_Trafos"

    ElseIf NormalizarSiglaSubestacao(local) = "GUO" Then
        ' Em GUO os sufixos nao seguem o padrao de UVN: "(LT)" usa _Trafos
        ' e "(LT e TR)" usa _LTs.
        If incluiTrafos Then
            ObterTagCLCN1 = "CLC.GUO.CLC.GUO.N1.BR07.N1_Atendido_LTs"
        Else
            ObterTagCLCN1 = "CLC.GUO.CLC.GUO.N1.BR07.N1_Atendido_Trafos"
        End If

    ElseIf InStr(UCase(local), "PONTA GROSSA") > 0 Or _
           InStr(UCase(local), "SE PGR") > 0 Then
        ' "(LT)" usa _Trafos e "(LT e TR)" usa _LTs.
        Select Case UCase(Trim(equipamento))
            Case "BARRA BR07BA", "BARRA BR07BB"
                If incluiTrafos Then
                    ObterTagCLCN1 = "CLC.PGR.CLC.PGR.N1.BR07.N1_Atendido_LTs"
                Else
                    ObterTagCLCN1 = "CLC.PGR.CLC.PGR.N1.BR07.N1_Atendido_Trafos"
                End If

            Case "BARRA BR10BA", "BARRA BR10BB"
                If incluiTrafos Then
                    ObterTagCLCN1 = "CLC.PGR.CLC.PGR.N1.BR10.N1_Atendido_LTs"
                Else
                    ObterTagCLCN1 = "CLC.PGR.CLC.PGR.N1.BR10.N1_Atendido_Trafos"
                End If

            Case Else
                ObterTagCLCN1 = ""
        End Select

    ElseIf NormalizarSiglaSubestacao(local) = "ARE" Then
        Select Case UCase(Trim(equipamento))
            Case "BARRA BR07BP", "BARRA BR07BPT", "BARRA BR07BT"
                ' Em ARE, "LT ou TR" usa _Trafos; caso contrario, _LTs.
                If ltOuTr Then
                    ObterTagCLCN1 = "CLC.ARE.CLC.ARE.N1.BR07.N1_Atendido_Trafos"
                Else
                    ObterTagCLCN1 = "CLC.ARE.CLC.ARE.N1.BR07.N1_Atendido_LTs"
                End If
            Case Else
                ObterTagCLCN1 = ""
        End Select

    ElseIf NormalizarSiglaSubestacao(local) = "UVN" Then
        Select Case UCase(Trim(equipamento))
            Case "BARRA BR07BA", "BARRA BR07BB"
                ' "(LT)" usa _Trafos e "(LT e TR)" usa _LTs.
                If incluiTrafos Then
                    ObterTagCLCN1 = "CLC.UVN.CLC.UVN.N1.BR07.N1_Atendido_LTs"
                Else
                    ObterTagCLCN1 = "CLC.UVN.CLC.UVN.N1.BR07.N1_Atendido_Trafos"
                End If
            Case Else
                ObterTagCLCN1 = ""
        End Select

    Else
        ObterTagCLCN1 = ""
    End If
End Function


' ============================================================================
' 04.07 | LEITURAS: POSICAO DE TAP DOS TRANSFORMADORES
' ============================================================================

Function ObterTagGPETAP(ByVal numeroTransformador, ByVal subestacao)
    ObterTagGPETAP = ""
    If subestacao = "UVN" Then
        Select Case CStr(numeroTransformador)
            Case "1", "01"
                ObterTagGPETAP = "GPE.UVN.UVN.TF_01.SC_TAP.Measurements.SC_TAP_TAP_FB"
            Case "2", "02"
                ObterTagGPETAP = "GPE.UVN.UVN.TF_02.SC_TAP.Measurements.SC_TAP_TAP_FB"
        End Select
        Exit Function
    End If
    If subestacao = "CRN" Then
        Select Case CStr(numeroTransformador)
            Case "1", "01"
                ObterTagGPETAP = "GPE.CRN.CRN.TF_01.SC_TAP.Measurements.SC_TAP_TAP_FB"
            Case "2", "02"
                ObterTagGPETAP = "GPE.CRN.CRN.TF_02.SC_TAP.Measurements.SC_TAP_TAP_FB"
        End Select
        Exit Function
    End If
    If subestacao = "GUO" Then
        Select Case CStr(numeroTransformador)
            Case "1", "01"
                ObterTagGPETAP = "GPE.GUO.GUO.TF_01.SC_TAP.Measurements.SC_TAP_TAP_FB"
            Case "2", "02"
                ObterTagGPETAP = "GPE.GUO.GUO.TF_02.SC_TAP.Measurements.SC_TAP_TAP_FB"
            Case "3", "03"
                ObterTagGPETAP = "GPE.GUO.GUO.TF_03.SC_TAP.Measurements.SC_TAP_TAP_FB"
        End Select
        Exit Function
    End If
    If subestacao = "IRN" Then
        Select Case CStr(numeroTransformador)
            Case "1", "01"
                ObterTagGPETAP = "GPE.IRN.IRN.TF_01.SC_TAP.Measurements.SC_TAP_TAP_FB"
            Case "2", "02"
                ObterTagGPETAP = "GPE.IRN.IRN.TF_02.SC_TAP.Measurements.SC_TAP_TAP_FB"
        End Select
        Exit Function
    End If
    If subestacao <> "PGR" Then Exit Function

    Select Case CStr(numeroTransformador)
        Case "1", "01"
            ObterTagGPETAP = "GPE.PGR.PGR.TF_01.SC_TAP.Measurements.SC_TAP_TAP_FB"
        Case "2", "02"
            ObterTagGPETAP = "GPE.PGR.PGR.TF_02.SC_TAP.Measurements.SC_TAP_TAP_FB"
        Case "3", "03"
            ObterTagGPETAP = "GPE.PGR.PGR.TF_03.SC_TAP.Measurements.SC_TAP_TAP_FB"
    End Select
End Function


' ============================================================================
' 05 | INFRAESTRUTURA: PARSER JSON
' Classe aspJSON mantida sem alteracoes executaveis.
' ============================================================================

Class aspJSON
    Public data
    Private p_JSONstring
    Private aj_in_string, aj_in_escape, aj_i_tmp, aj_char_tmp
    Private aj_s_tmp, aj_line_tmp, aj_line, aj_lines
    Private aj_currentlevel, aj_currentkey, aj_currentvalue
    Private aj_newlabel, aj_XmlHttp, aj_RegExp, aj_colonfound

    Private Sub Class_Initialize()
        Set data = Collection()

        Set aj_RegExp = New RegExp
        aj_RegExp.Pattern = "\s{0,}(\S{1}[\s,\S]*\S{1})\s{0,}"
        aj_RegExp.Global = False
        aj_RegExp.IgnoreCase = True
        aj_RegExp.Multiline = True
    End Sub

    Private Sub Class_Terminate()
        Set data = Nothing
        Set aj_RegExp = Nothing
    End Sub

    Public Function Collection()
        Set Collection = CreateObject("Scripting.Dictionary")
    End Function

    Public Sub LoadJSONString(ByVal JSONString)
        p_JSONstring = CleanUpJSONstring(JSONString)
        aj_lines = Split(p_JSONstring, Chr(13) & Chr(10))

        Dim level(99)
        aj_currentlevel = 1
        Set level(aj_currentlevel) = data

        For Each aj_line In aj_lines
            aj_currentkey = ""
            aj_currentvalue = ""

            If InStr(aj_line, ":") > 0 Then
                aj_in_string = False
                aj_in_escape = False
                aj_colonfound = False

                For aj_i_tmp = 1 To Len(aj_line)
                    If aj_in_escape Then
                        aj_in_escape = False
                    Else
                        Select Case Mid(aj_line, aj_i_tmp, 1)
                            Case """"
                                aj_in_string = Not aj_in_string

                            Case ":"
                                If Not aj_in_escape And Not aj_in_string Then
                                    aj_currentkey = Left(aj_line, aj_i_tmp - 1)
                                    aj_currentvalue = Mid(aj_line, aj_i_tmp + 1)
                                    aj_colonfound = True
                                    Exit For
                                End If

                            Case "\"
                                aj_in_escape = True
                        End Select
                    End If
                Next

                If aj_colonfound Then
                    aj_currentkey = aj_Strip( _
                        aj_JSONDecode(aj_currentkey), _
                        """" _
                    )

                    If Not level(aj_currentlevel).Exists(aj_currentkey) Then
                        level(aj_currentlevel).Add aj_currentkey, ""
                    End If
                End If
            End If

            If Right(aj_line, 1) = "{" Or Right(aj_line, 1) = "[" Then
                If Len(aj_currentkey) = 0 Then
                    aj_currentkey = level(aj_currentlevel).Count
                End If

                Set level(aj_currentlevel).Item(aj_currentkey) = Collection()
                Set level(aj_currentlevel + 1) = _
                    level(aj_currentlevel).Item(aj_currentkey)

                aj_currentlevel = aj_currentlevel + 1
                aj_currentkey = ""

            ElseIf Right(aj_line, 1) = "}" Or _
                   Right(aj_line, 1) = "]" Or _
                   Right(aj_line, 2) = "}," Or _
                   Right(aj_line, 2) = "]," Then

                aj_currentlevel = aj_currentlevel - 1

            ElseIf Len(Trim(aj_line)) > 0 Then
                If Len(aj_currentvalue) = 0 Then
                    aj_currentvalue = aj_line
                End If

                aj_currentvalue = getJSONValue(aj_currentvalue)

                If Len(aj_currentkey) = 0 Then
                    aj_currentkey = level(aj_currentlevel).Count
                End If

                level(aj_currentlevel).Item(aj_currentkey) = aj_currentvalue
            End If
        Next
    End Sub

    Private Function CleanUpJSONstring(aj_originalstring)
        aj_originalstring = Replace(aj_originalstring, Chr(13) & Chr(10), "")
        aj_originalstring = Mid(aj_originalstring, 2, Len(aj_originalstring) - 2)

        aj_in_string = False
        aj_in_escape = False
        aj_s_tmp = ""

        For aj_i_tmp = 1 To Len(aj_originalstring)
            aj_char_tmp = Mid(aj_originalstring, aj_i_tmp, 1)

            If aj_in_escape Then
                aj_in_escape = False
                aj_s_tmp = aj_s_tmp & aj_char_tmp
            Else
                Select Case aj_char_tmp
                    Case "\"
                        aj_s_tmp = aj_s_tmp & aj_char_tmp
                        aj_in_escape = True

                    Case """"
                        aj_s_tmp = aj_s_tmp & aj_char_tmp
                        aj_in_string = Not aj_in_string

                    Case "{", "["
                        aj_s_tmp = aj_s_tmp & aj_char_tmp & _
                            aj_InlineIf(aj_in_string, "", Chr(13) & Chr(10))

                    Case "}", "]"
                        aj_s_tmp = aj_s_tmp & _
                            aj_InlineIf(aj_in_string, "", Chr(13) & Chr(10)) & _
                            aj_char_tmp

                    Case ","
                        aj_s_tmp = aj_s_tmp & aj_char_tmp & _
                            aj_InlineIf(aj_in_string, "", Chr(13) & Chr(10))

                    Case Else
                        aj_s_tmp = aj_s_tmp & aj_char_tmp
                End Select
            End If
        Next

        CleanUpJSONstring = ""
        aj_s_tmp = Split(aj_s_tmp, Chr(13) & Chr(10))

        For Each aj_line_tmp In aj_s_tmp
            aj_line_tmp = Replace(Replace(aj_line_tmp, Chr(10), ""), Chr(13), "")
            CleanUpJSONstring = CleanUpJSONstring & _
                aj_Trim(aj_line_tmp) & Chr(13) & Chr(10)
        Next
    End Function

    Private Function getJSONValue(ByVal val)
        val = Trim(val)

        If Left(val, 1) = ":" Then val = Mid(val, 2)
        If Right(val, 1) = "," Then val = Left(val, Len(val) - 1)

        val = Trim(val)

        Select Case val
            Case "true"
                getJSONValue = True

            Case "false"
                getJSONValue = False

            Case "null"
                getJSONValue = Null

            Case Else
                If InStr(val, """") = 0 Then
                    If IsNumeric(val) Then
                        getJSONValue = CDbl(val)
                    Else
                        getJSONValue = val
                    End If
                Else
                    If Left(val, 1) = """" Then val = Mid(val, 2)
                    If Right(val, 1) = """" Then val = Left(val, Len(val) - 1)
                    getJSONValue = aj_JSONDecode(Trim(val))
                End If
        End Select
    End Function

    Private Function aj_JSONDecode(ByVal val)
        val = Replace(val, "\""", """")
        val = Replace(val, "\\", "\")
        val = Replace(val, "\/", "/")
        val = Replace(val, "\b", Chr(8))
        val = Replace(val, "\f", Chr(12))
        val = Replace(val, "\n", Chr(10))
        val = Replace(val, "\r", Chr(13))
        val = Replace(val, "\t", Chr(9))
        aj_JSONDecode = Trim(val)
    End Function

    Private Function aj_InlineIf(condition, returntrue, returnfalse)
        If condition Then
            aj_InlineIf = returntrue
        Else
            aj_InlineIf = returnfalse
        End If
    End Function

    Private Function aj_Strip(ByVal val, stripper)
        If Left(val, 1) = stripper Then val = Mid(val, 2)
        If Right(val, 1) = stripper Then val = Left(val, Len(val) - 1)
        aj_Strip = val
    End Function

    Private Function aj_Trim(val)
        aj_Trim = Trim(val)

        Do While Left(aj_Trim, 1) = Chr(9)
            aj_Trim = Mid(aj_Trim, 2)
        Loop

        Do While Right(aj_Trim, 1) = Chr(9)
            aj_Trim = Left(aj_Trim, Len(aj_Trim) - 1)
        Loop

        aj_Trim = Trim(aj_Trim)
    End Function
End Class


' ============================================================================
' 06 | ROTINA VAZIA
' O trecho original terminava em Sub Vazia(), sem End Sub.
' ============================================================================

Sub Vazia()
End Sub