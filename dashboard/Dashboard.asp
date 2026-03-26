<html>
<head>
<style type="text/css">
#config *{
	font-size: 10px !important;
	color: #848080 !important;
}

#tabCorpo:hover{ 
	background-color:#ffffdd !important; 
}

#config{
	border-style: solid;
	border-width: 0px;
	border-color: red;
	width: 95%;
	margin: auto;
}

#tab1 td{
	border-radius: 3px;
	color: white
}
html *{
	text-transform: uppercase !important;
	font-family:Segoe UI !important;
}


</style>
<%
Set conexao = Server.CreateObject("ADODB.Connection")
DataSource = "DRIVER={MySQL ODBC 3.51 Driver};SERVER=localhost;PORT=3307;DATABASE=bitnami_redmine;USER=consulta;PASSWORD=C0nsult4;OPTION=3;"
conexao.Open DataSource


id = request.querystring("id")
area = request.querystring("area")
refresh = request.querystring("refresh")

if area = "" then area = 0 end if
if refresh = "" then refresh = 30 end if

Query = "select i.id, left(i.subject,50) subject, s.name, concat(u.firstname,' ',u.lastname), e.name, p.name, DATE_FORMAT(i.created_on,'%d/%m/%Y') AS 'DATA ABERTURA', DATE_FORMAT(i.created_on,'%H:%i') AS 'HORA ABERTURA', TIMESTAMPDIFF(minute,i.created_on,NOW())  , DATE_FORMAT(i.updated_on,'%d/%m/%Y') AS 'DATA ALTERACAO' from issues i join issue_statuses s on s.id = i.status_id left join users u on u.id = assigned_to_id join projects p on p.id = i.project_id join enumerations e on e.id = i.priority_id and e.type = 'IssuePriority' where (p.id = " & area & " or p.parent_id = " & area & ") and s.is_closed = 0 and i.status_id <> 4 order by 9 desc;"
'response.write query
set RecSet = conexao.execute(Query)
set RecSet2 = conexao.execute(Query)

Query = "SELECT p1.id, replace(p2.name,'# ',''), p1.name FROM projects p1 left join projects p2 on p2.id = p1.parent_id where p1.status = 1 order by 2, 3 asc;"
set RecSet3 = conexao.execute(Query)

Query = "SELECT replace(p2.name,'# ',''), p1.name FROM projects p1 left join projects p2 on p2.id = p1.parent_id where p1.id = " & area
set RecSet4 = conexao.execute(Query)
do while not recset4.eof
areaNome = recset4(0) & " / " & recset4(1)
	if isnull(recset4(0)) then
		areaNome = recset4(1)
	end if
recset4.movenext
loop

teveUrl = 0
lista = split(id,",")
url = "?"

alerta = 0
do while not recset2.eof
	url = url & "id=" & RecSet2(0) & "&"
	'response.write "url:" & url & "<br>"
	for each x in lista
	teveUrl = 1
	'response.write "sql:" & RecSet2(0) & " | x:" & x & "<br>"
	tem = 0
		if cdbl(RecSet2(0)) = cdbl(x) then
			tem = 1
			exit for
		end if
	next
	if tem = 0 then
		alerta = 1
		'response.write "alertou<br>"
	end if
recset2.movenext
loop

url = url & "refresh=" & refresh & "&area=" & area

'url = url + "&&"
'url = replace(url,"&&&","")



fundo = ""
if alerta = 1 then
fundo = "background=""alerta.gif"""
end if

'response.write teveUrl

%>
<meta http-equiv="Refresh" content="<%=refresh%>; Dashboard.asp<%=url%>">
<%
if alerta = 1 and teveUrl = 1 then 
%>
<style type="text/css">
body {
	background-image: url(alerta.gif);
}
<%
end if
%>
</style>
<link rel='shortcut icon' href='favicon.ico'/>
<title>Dashboard Redmine</title>
</head>
<%
if alerta = 1 and teveUrl = 1 then 
%>
<body onload="document.getElementById('som').play()">
<%
else
%>
<body>
<%
end if
%>
<audio id="som" src="som.mp3" preload="auto"></audio>
<center>
<table id="tab1" width="95%">
			<tr> 
				<td width="10%" height= "80px"; nowrap bgcolor="#467aa7"><div align="center"><font size="6" face="Verdana">&nbsp;<%=left(time,5)%>&nbsp;</font></div></td>
				<td width="90%" height= "80px"; nowrap bgcolor="#467aa7" style="background-image:url(logoBranco.png); background-repeat: no-repeat; background-size: 110px; background-position: 8px 10px"><div align="center"><font size="6" face="Verdana">&nbsp;<%=areaNome%>&nbsp;</font></div></td>
			</tr>
		</table>
<br>

		<table id="tabChamados" width="95%" border="1" cellpadding="0" cellspacing="0" bordercolor="#f1f1f1" style="border-color: #000 border: 8px solid black; border-collapse: collapse">
			<tr> 
				<td border="8" nowrap bgcolor="#EEEEEE"><div align="center"><font size="4" color="#169" face="Verdana"><b>&nbsp;ID&nbsp;</b></font></div></td>
				<td border="8" nowrap bgcolor="#EEEEEE"><div align="center"><font size="4" color="#169" face="Verdana"><b>&nbsp;TITULO&nbsp;</b></font></div></td>
				<td border="8" nowrap bgcolor="#EEEEEE"><div align="center"><font size="4" color="#169" face="Verdana"><b>&nbsp;SITUACAO&nbsp;</b></font></div></td>
				<td border="8" nowrap bgcolor="#EEEEEE"><div align="center"><font size="4" color="#169" face="Verdana"><b>&nbsp;ATRIBUIDO PARA&nbsp;</b></font></div></td>
				<td border="8" nowrap bgcolor="#EEEEEE"><div align="center"><font size="4" color="#169" face="Verdana"><b>&nbsp;ABERTO EM&nbsp;</b></font></div></td>
				<td border="8" nowrap bgcolor="#EEEEEE"><div align="center"><font size="4" color="#169" face="Verdana"><b>&nbsp;MINUTOS&nbsp;</b></font></div></td>
				<td border="8" nowrap bgcolor="#EEEEEE"><div align="center"><font size="4" color="#169" face="Verdana"><b>&nbsp;ALTERADO EM&nbsp;</b></font></div></td>
			</tr>
			<%	
			i = 1
			do while not recset.eof
			i = i + 1
			div = i mod 2
			zebra = "#f6f7f8"
			if div = 1 then zebra = "#ffffff" end if
			
			%>
			<tr > 
				<td id="tabCorpo" style="border-color: #000 border: 8px solid black; border-collapse: collapse" border="8" bgcolor="<%=zebra%>" align="center" nowrap><font size="4" face="Verdana"><b>&nbsp;<a style="color: #169; text-decoration: none;" target="_blank" href="https://helpdesk.sesc-sc.com.br/redmine/issues/<%=RecSet(0)%>"><%=RecSet(0)%>&nbsp;</b></a></font></td>
				<td id="tabCorpo" style="border-color: #000 border: 8px solid black; border-collapse: collapse" border="8" bgcolor="<%=zebra%>" align="center" nowrap><font size="4" face="Verdana"><b>&nbsp;<a style="color: #169; text-decoration: none;" target="_blank" href="https://helpdesk.sesc-sc.com.br/redmine/issues/<%=RecSet(0)%>"><%=RecSet(1)%>&nbsp;</b></a></font></td>
				<td style="border-color: #000 border: 8px solid black; border-collapse: collapse" border="8" bgcolor="<%=zebra%>" align="center" nowrap><font size="4" face="Verdana">&nbsp;<%=RecSet(2)%>&nbsp;</font></td>
				<td style="border-color: #000 border: 8px solid black; border-collapse: collapse" border="8" bgcolor="<%=zebra%>" align="center" nowrap><font size="4" face="Verdana">&nbsp;<%=RecSet(3)%>&nbsp;</font></td>
				<td style="border-color: #000 border: 8px solid black; border-collapse: collapse" border="8" bgcolor="<%=zebra%>" align="center" nowrap><font size="4" face="Verdana">&nbsp;<%=RecSet(6)%>&nbsp;<%=RecSet(7)%>&nbsp;</font></td>
				<td style="border-color: #000 border: 8px solid black; border-collapse: collapse" border="8" bgcolor="<%=zebra%>" align="center" nowrap><font size="4" face="Verdana">&nbsp;<%=RecSet(8)%>&nbsp;</font></td>
				<td style="border-color: #000 border: 8px solid black; border-collapse: collapse" border="8" bgcolor="<%=zebra%>" align="center" nowrap><font size="4" face="Verdana">&nbsp;<%=RecSet(9)%>&nbsp;</font></td>
			</tr>
			<%
			recset.movenext
			loop
			%>
		</table>
	</div>
	
		<br>
	</center>
	
	
	<div id="config">
		<form action="Dashboard.asp?">
		
		<legend><font color="#000" size="1" face="Verdana"><b>Configuracoes:</b></font></legend>
			<table border="0" cellpadding="2" cellspacing="0" >
				<tr> 
					<td nowrap bgcolor=""><font color="#000" size="1" face="Verdana">Area:<br></font></td>
					<td nowrap bgcolor="">
						<select name="area" required >
							<%
							do while not recset3.eof
							seleciona = ""
							if cint(area) = cint(RecSet3(0)) then 
							seleciona = "selected"
							end if
							%>
							<option <%=seleciona%> value="<%=RecSet3(0)%>"><%=RecSet3(1)%> - <%=RecSet3(2)%></option>
							<%
							recset3.movenext
							loop
							%>
						</select>
					</td>
				
					<td nowrap bgcolor=""><font color="#000" size="1" face="Verdana">&nbsp;Refresh:<br></font></td>
					<td nowrap bgcolor="">
						<select name="refresh" required>
							<%
								s1 = ""
								s2 = ""
								s3 = ""
								if refresh = 10 then s1 = "selected" end if
								if refresh = 20 then s2 = "selected" end if
								if refresh = 30 then s3 = "selected" end if
							%>
							<option <%=s1%> value="10">10 Segundos</option>
							<option <%=s2%> value="20">20 Segundos</option>
							<option <%=s3%> value="30">30 Segundos</option>
						</select>
					</td>
					<td nowrap bgcolor="">&nbsp;<input type="submit" value="Aplicar"/></td>
				</tr>                                                                                                                                
				
			</table>
			
		
		</form>
	</div>
	
	
	
</body>
</html>