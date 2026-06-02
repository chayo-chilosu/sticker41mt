<!-- #INCLUDE FILE="connection.inc" -->
<%
	Dim count
	Dim SQLstr

	Set linksRec = Server.CreateObject("ADODB.Recordset")
	Set objConn = Server.CreateObject ("ADODB.Connection")
	
	objConn.Open strConnect
	func = Request.QueryString("func")
	'SECURITY--------
	SET sysRec = objConn.Execute ("SELECT * FROM system;")
	login = sysRec("user")
	pass = sysRec("pass")
	If Request.Cookies("linkmax2login")("login") = "" AND Request.Cookies("linkmax2login")("pass") = "" then
		Response.Redirect "passcheck.asp"
	End If
	'----------------

	SQLstr = "SELECT * FROM links WHERE active = False;"
	linksRec.Open SQLstr, ObjConn, 3, 1, &H0001
	count = linksRec.RecordCount
	linksRec.Close
	objConn.Close
	Set sysRec = Nothing
	Set linksRec = Nothing
	Set objConn = Nothing
%>


<html>

<head>
<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">
<meta name="GENERATOR" content="Microsoft FrontPage 4.0">
<meta name="ProgId" content="FrontPage.Editor.Document">
<title>New Page 2</title>
<base target="main">
</head>

<body topmargin="0" leftmargin="2" bgcolor="#FFFFFF" text="#000000">

<table border="1" width="100%" bordercolor="#FF8C40" cellspacing="0" cellpadding="0">
  <tr>
    <td width="100%" bgcolor="#E6BD6A"><font face="Verdana" size="2"><b>Main
      Menu</b></font></td>
  </tr>
  <tr>
    <td width="100%">&nbsp;<br>
      &nbsp;<font face="Verdana" size="2"><b><img border="0" src="images/dot.gif" align="absmiddle">
      <a href="admin-approve.asp">Approve Links (<%=count%>)</a></b>
      </font>
      <p><b><font face="Verdana" size="2">&nbsp;<img border="0" src="images/dot.gif" align="absmiddle">
      <a href="admin-links.asp">Edit Links</a></font></b></p>
      <p><b><font face="Verdana" size="2">&nbsp;<img border="0" src="images/dot.gif" align="absmiddle">
      </font></b><font face="Verdana" size="2"><b><a href="admin-cats.asp">Edit Categories</a></b></font></p>
      <p><b><font face="Verdana" size="2">&nbsp;<img border="0" src="images/dot.gif" align="absmiddle">
      </font></b><a href="admin-system.asp"><font size="2" face="Verdana"><b>System
      Setup<br>
      </b></font></a><font size="2" face="Verdana"><b>&nbsp;</b></font></td>
  </tr>
</table>

<table border="0" width="100%" cellspacing="0" cellpadding="0">
  <tr>
    <td width="100%">&nbsp;</td>
  </tr>
</table>

<table border="1" width="100%" bordercolor="#FF8C40" cellspacing="0" cellpadding="0">
  <tr>
    <td width="100%" bgcolor="#E6BD6A"><font face="Verdana" size="2"><b>Online
      Resources</b></font></td>
  </tr>
  <tr>
    <td width="100%" align="left">
      <p align="left">&nbsp;<br>
      &nbsp;<font face="Verdana" size="2">
      <b><img border="0" src="images/dot.gif" align="absmiddle">
      <a href="http://www.webavail.com/graphics.html" target="main">Web Graphics</a>
      </b>
      </font><p align="left"><b><font face="Verdana" size="2">&nbsp;<img border="0" src="images/dot.gif" align="absmiddle">
      <a href="http://www.webmaster-solutions.com/community" target="main">Support
      Forum</a></font></b><p align="left"><b><font face="Verdana" size="2">&nbsp;<img border="0" src="images/dot.gif" align="absmiddle">
      <a href="http://www.webavail.com">WebAvail.Com</a></font></b>
      <p align="left"><b><font face="Verdana" size="2">&nbsp;<img border="0" src="images/dot.gif" align="absmiddle">
      <a href="http://www.webmaster-solutions.com/adhit.asp?id=flicks" target="_top">Flicks Software</a></font></b>
      <font face="Verdana" size="2"><b><a href="admin-system.asp"><br>
      </a>&nbsp;</b></font></td>
  </tr>
</table>

</body>

</html>
