<!-- #INCLUDE FILE="connection.inc" -->
<%

	Dim func
	
	Set catsRec = Server.CreateObject("ADODB.Recordset")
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
	Set catsRec = objConn.Execute("SELECT * FROM cats WHERE catid = " & func & ";")
	
%>
<html>

<head>
<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">
<title></title>
</head>

<body bgcolor="#FFFFFF" text="#000000" topmargin="0" leftmargin="0">
<div align="center">
  <center>
<table border="1" width="600" bordercolor="#FF6600" cellspacing="0" cellpadding="0">
  <tr>
    <td width="100%" bgcolor="#FFAD77"><font face="Verdana" size="2"><b>Category Editor</b></font></td>
  </tr>

  <tr>
    <td width="100%">&nbsp;<form action="admin-cats.asp?func=update&catid=<%= catsRec("catid")%>" method="POST">
    <p align="center">
    &nbsp;<font face="Verdana" size="2"><b>Enter a new name: </b></font> <input type="text" name="name" size="32" value="<%= catsRec("name")%>"><input type="submit" name="submit" value="Update">
    
    </form></td>
  </tr>
</table>
  </center>
</div>
</body>

</html>
<%
Set catsRec = Nothing
Set sysRec = Nothing
objConn.Close
Set objConn = Nothing
%>
