<!-- #include file="includes/xqrtopqqetyynmkgfdconexao.asp" -->
<%'' <!-- #include file="includes/osdifuqwslasdaplplasvalida_usuario.asp" --> 

abrirConexao()

dim cod_vendedor, cod_producao
cod_producao = request.queryString("p")
cod_vendedor = request.queryString("v")


function statusPedidoFormando(cod_formando, conexao_aberta)

	if not conexao_aberta then
		abrirConexao()
	end if

	Dim rs, retorno

	Set rs = ObjConexao.Execute("SELECT * FROM TB_PEDIDOS_FORMANDOS WHERE cod_formando = "&sqlNumero(cod_formando))
	if not rs.Eof then
		retorno = "Sim"
	else
		retorno = "Não"
	end if
	rs.close
	set rs = nothing

	if not conexao_aberta then
		feharConexao()
	end if 

statusPedidoFormando = retorno
end function

'Buscamos informações gerais

dim nome_vendedor, descricao_producao, numero_lote, qtd_lote

Set rs = ObjConexao.Execute("select P.DESCRICAO, PL.LOTE, PL.QTD_FORMANDOS_INICIAL, VND.NOME_VENDEDOR from TB_PRODUCAO as P inner join TB_PRODUCAO_LOTES as PL on P.COD_PRODUCAO = PL.COD_PRODUCAO inner join TB_VENDEDORES as VND on PL.COD_VENDEDOR_INICIAL = VND.COD_VENDEDOR WHERE  VND.COD_VENDEDOR = "&sqlNumero(cod_vendedor)&" AND P.COD_PRODUCAO = "&sqlNumero(cod_producao))
if not rs.Eof then
	nome_vendedor = rs("NOME_VENDEDOR")
	descricao_producao = rs("descricao")
	numero_lote = rs("LOTE")
	qtd_lote = rs("QTD_FORMANDOS_INICIAL")
else
	response.write("Não encontramos as informações solicitadas")
	response.end()
end if
rs.close
set rs = nothing


%>

<html>
	<head>
		<meta http-equiv="Content-Type" content="text/html; charset=iso-8859-1" />
		<title>Relátorio de observações feitas por vendedores por Produção</title>
		<style>
			body{
				font-family: arial;
				font-size: 10px;
			}
			table {
				width: 99%;
				font-size: 12px;
			}
			.collapse{
				border: 1px solid #000;
				border-collapse: collapse;
			}
		</style>
	</head>
	<body>

	<h2 align="center">Relátorio de observações feitas por vendedores por Produção</h2>
		<table>
			<tr>
				<th width="100px" align="left">Vendedor:</th>
				<td align="left"><%=nome_vendedor%></td>
			</tr>
			<tr>
				<th align="left">Produção:</th>
				<td align="left"><%=cod_producao%> - <%=descricao_producao%> / lote <%=numero_lote%> (<%=qtd_lote%> fichas)</td>
			</tr>
		</table>


		<%
		cod_formando = ""
		count = 0
		Set rs = ObjConexao.Execute("SELECT FIH.*, FI.NOME_FORMANDO, U.NOME, VND.NOME_VENDEDOR FROM stillos3.TB_FICHAS_IDENTIFICACAO_HISTORICO as FIH inner join TB_FICHAS_IDENTIFICACAO AS FI on FIH.COD_FORMANDO = FI.COD_FORMANDO inner join TB_ADM_USUARIOS as U on U.COD_USUARIO = FIH.GERADO_POR left join TB_VENDEDORES as VND on VND.COD_VENDEDOR = FIH.COD_VENDEDOR where FIH.cod_vendedor = "&sqlNumero(cod_vendedor)&" and COD_PRODUCAO = "&sqlNumero(cod_producao)&" order by cod_formando, id desc")
		if not rs.eof then
			while not rs.Eof
			count = count  + 1

			if cod_formando <> rs("cod_formando") then
				cod_formando = rs("cod_formando")

				if count > 1 then
					%>
						</table>
							</td>
						</tr>
					</table>	

					<%
				end if 

				%>
				<br>
				<table border="1" class='collapse'  cellpadding="5">
				<tr>
					<th align="left">Formando: <%=cod_formando%>1 - <%=rs("nome_formando")%> </th>
					<td width="70px" align="rigth"><b>Vendido:</b><%=statusPedidoFormando(cod_formando, true)%></td>
				</tr>
				<tr>
					<td align="center" colspan="2">
						<table border="1" class="collapse" cellpadding="3">
						<tr>
							<th width="75%">Mensagem</th>
							<th>Data</th>
						</tr>
				<%
			end if
			
			%>	
				<tr>
					<td><%=rs("mensagem")%> </td>
					<td align="center"><%=arrumaData(rs("data_cadastro"))%></td>
				</tr>
			<%
			rs.movenext
			Wend
		end if
			%>
				</table>
				</td>
			</tr>
		</table>
	</body>
</html>