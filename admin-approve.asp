<!-- #INCLUDE FILE="connection.inc" -->
<%
	Dim func
	Dim linkRec
	Dim catsRec
	Dim login
	Dim pass

	Set linkRec = Server.CreateObject("ADODB.Recordset")
	Set catsRec = Server.CreateObject("ADODB.Recordset")
	Set sysRec = Server.CreateObject("ADODB.Recordset")
	Set objConn = Server.CreateObject ("ADODB.Connection")
	
	objConn.Open strConnect
	
	'SECURITY--------
	SET sysRec = objConn.Execute ("SELECT * FROM system;")
	login = sysRec("user")
	pass = sysRec("pass")
	If Request.Cookies("linkmax2login")("login") = "" AND Request.Cookies("linkmax2login")("pass") = "" then
		Response.Redirect "passcheck.asp"
	End If
	'----------------
	func = Request.QueryString("func")
	if func = "approve" then
		objConn.Execute ("UPDATE links SET active = TRUE WHERE linkid = " & Request.QueryString("linkid") & ";")
	end if
	if func = "delete" then
		objConn.Execute ("DELETE FROM links WHERE linkid = "& Request.QueryString("linkid") & ";")
	end if

%>
<html>

<head>
<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">
<title></title>
</head>

<body bgcolor="#FFFFFF" text="#000000" topmargin="0" leftmargin="0">
<table border="1" width="100%" bordercolor="#FF8C40" cellspacing="0" cellpadding="0">
  <tr>
    <td width="100%" bgcolor="#E6BD6A"><font face="Verdana" size="2"><b>&nbsp;Approve
      Links</b></font></td>
  </tr>
  <tr>
    <td width="100%">&nbsp;<%


Set catsRec = objConn.Execute ("SELECT * FROM cats ORDER BY name ASC;")

	While NOT catsRec.EOF
		Set linkRec = ObjConn.Execute ("SELECT * FROM links WHERE catid = " & catsRec("catid") & " AND active = False " & SortSQL & ";")
		
		%>
<div align="center">
  <center>
  <table border="0" width="700" cellspacing="0" cellpadding="0" bgcolor="#E9E9E9">
    <tr>
      <td width="100%">&nbsp;<b><font face="Verdana" size="3"><%= catsRec("name")%></font></b></td>
    </tr>
  </table>
  </center>
</div>
<p><%
		If linkRec.BOF then
			Response.Write "<CENTER><font face=""Verdana"" size=""3"">No links to approve in this category</font></CENTER>"
		end if
		While NOT linkRec.EOF
			%></p>
<div align="center">
  <center>
  <table border="0" width="650" cellspacing="0" cellpadding="0">
    <tr>
      <td width="514"><font face="Verdana" size="2"><b><a href="redir.asp?link=<%= linkRec("linkid")%>"><%= linkRec("title")%></a>
        -&nbsp; <%= linkRec("description")%>  </b></font><font face="Verdana" size="1">(hits: <%= linkRec("hits")%> )
        [<%= linkRec("datein")%>]</font></td>
  </center>
      <td width="132">
        <p align="right"><font face="Verdana" size="2"><b><a href="admin-approve.asp?func=approve&linkid=<%= linkRec("linkid")%>">Approve</a>
        | <a href="admin-approve.asp?func=delete&linkid=<%= linkRec("linkid")%>">Delete</a></b></font></td>
    </tr>
  </table>
</div>
<p><font face="Verdana" size="2"><b>&nbsp;
			<%
			linkRec.MoveNext
		Wend
		catsRec.MoveNext
	Wend


	objConn.Close
	Set linkRec = Nothing
	Set catsRec = Nothing

%>
 </td>
  </tr>
</table>
</body>

</html>
