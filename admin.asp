<!-- #INCLUDE FILE="connection.inc" -->
<%
	Dim login
	Dim pass
	
	Set objConn = Server.CreateObject("ADODB.Connection")
	Set sysRec = Server.CreateObject("ADODB.Recordset")
	objConn.Open strConnect
	Set sysRec = objConn.Execute("SELECT * FROM system;")
	
	login = sysRec("user")
	pass = sysRec("pass")
	
	set sysRec = Nothing
	objConn.Close
	Set objConn = Nothing

	If Request.Cookies("linkmax2login")("login") = "" AND Request.Cookies("linkmax2login")("pass") = "" then
		Response.Redirect "passcheck.asp"
	End If
	If Request.Cookies("linkmax2login")("login") <> login OR Request.Cookies("linkmax2login")("pass") <> pass then
		Response.Redirect "passcheck.asp?error=1"
	End If
%>
<html>

<head>
<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">
<title>LinkMax 2 Admin</title>
</head>

<frameset rows="47,*" framespacing="0" border="0" frameborder="0">
  <frame name="banner" scrolling="no" noresize target="contents" src="admin-top.htm">
  <frameset cols="190,*">
    <frame name="contents" target="main" src="admin-menu.asp" scrolling="auto">
    <frameset rows="*,109">
    <frame name="main" scrolling="auto" src="admin-main.htm" target="_self">
      <frame name="main1" src="admin-supp.htm" scrolling="auto" target="_self">
    </frameset>
  </frameset>
  <noframes>
  <body topmargin="0" leftmargin="0">

  <p>This page uses frames, but your browser doesn't support them.</p>

  </body>
  </noframes>
</frameset>

</html>
