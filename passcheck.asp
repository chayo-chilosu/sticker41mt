<!-- #INCLUDE FILE="connection.inc" -->
<%
	Dim login
	Dim pass
	Dim msg
	
	Set objConn = Server.CreateObject("ADODB.Connection")
	Set sysRec = Server.CreateObject("ADODB.Recordset")
	objConn.Open strConnect
	Set sysRec = objConn.Execute("SELECT * FROM system;")


	if Request.QueryString("error") = "1" then
		msg = "Incorrect login/password combination"
	else
		msg = ""
	end if
	
	login = sysRec("user")
	pass = sysRec("pass")
	
	set sysRec = Nothing

	objConn.Close

	Set objConn = Nothing

	if not isempty (Request.Form("pass")) then
		Response.Cookies("linkmax2login")("pass") = Request.Form("pass")
		Response.Cookies("linkmax2login")("login") = Request.Form("login")
		Response.Cookies("linkmax2login").Expires = Date + 1
		Response.Redirect "admin.asp"
	else

%>
<html>

<head>
<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">
<title></title>
</head>

<body bgcolor="#FFFFFF" text="#000000">
<div align="center">
  <center>
  <table border="0" width="700" cellspacing="0" cellpadding="0">
    <tr>
      <td width="100%"><img border="0" src="images/logo2.gif" width="235" height="41"></td>
    </tr>
    <tr>
      <td width="100%" bgcolor="#7080BD">
        <hr noshade size="1" color="#FFFFFF">
      </td>
    </tr>
    <tr>
      <td width="100%" bgcolor="#7080BD">
        <p align="center"><b><i><font face="Verdana" size="3" color="#FFFFFF">LOGIN&nbsp;<br>
        </font>        </i></b><font face="Verdana" size="2" color="#FF0000"><span style="background-color: #FFFF00">
<%= msg%>        </span></font></p>
      </center>
      <form action="passcheck.asp" method="POST">
      <div align="center">
        <table border="0" width="450" cellspacing="0" cellpadding="0">
          <tr>
            <td width="148">
              <p align="right"><font face="Verdana" size="2" color="#FFFFFF"><b>Login:</b></font></td>
            <center>
            <td width="298"><input type="text" name="login" size="20"></td>
            </tr>
            </center>
          <tr>
            <td width="148">
              <p align="right"><font face="Verdana" size="2" color="#FFFFFF"><b>Password:</b></font></td>
            <center>
            <td width="298"><input type="password" name="pass" size="20"></td>
            </tr>
            </table>
        </div>&nbsp;<br>
<input type="submit" name="submit" value="Login"> </form> </center>
      </td>
    </tr>
    <tr>
      <td width="100%" bgcolor="#7080BD">
        <hr noshade size="1" color="#FFFFFF">
      </td>
    </tr>
  <tr>
    <td width="100%">
      <p align="right"><img border="0" src="images/our-logo.gif" width="260" height="22"></td>
  </tr>
  </table>
</div>
</body>

</html>
<%end if%>
