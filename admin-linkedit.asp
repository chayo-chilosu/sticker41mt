<!-- #INCLUDE FILE="connection.inc" -->
<%

	Dim func

	Set linksRec = Server.CreateObject("ADODB.Recordset")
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
	Set linksRec = objConn.Execute("SELECT * FROM links WHERE linkid = " & func & ";")
	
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
      <td width="100%" bgcolor="#FFAD77"><font face="Verdana" size="2"><b>Links
        Editor</b></font></td>
    </tr>
    <tr>
      <center>
      <td width="100%">&nbsp;</center>
      <form action="admin-links.asp?func=update&linkid=<%= linksRec("linkid")%>" method="post">
        <p align="center"><font face="Verdana" size="2"><b>Title:</b></font><input type="text" size="20" name="title" value="<%=linksRec("title")%>">&nbsp;
        <b><font face="Verdana" size="2">URL:</font></b><input type="text" size="20" name="url" value="<%=linksRec("url")%>">&nbsp;
        <b><font face="Verdana" size="2">Category:</font></b><select size="1" name="catid">
          <% 
        Set catsRec = objConn.Execute ("SELECT * FROM cats;") 
        While Not catsRec.EOF 
        Response.Write "<option value=""" & catsRec("catid") & """" 
 			if linksRec("catid") = catsRec("catid") then
 				Response.Write "Selected"
 			end if
        Response.Write ">" & catsRec("name") & "</option>" & chr(13) 
        catsRec.MoveNext 
        Wend 
          %>
        </select><br>
        &nbsp;<textarea rows="2" cols="48" name="description"><%=linksRec("description")%></textarea>&nbsp;<br>
        <input type="submit" value="Modify Link" name="submit"></p>
      </form>
      </td>
    </tr>
  </table>
  </center>
</div>
</body>

</html>
<%
	Set catsRec = Nothing
	Set linksRec = Nothing
	Set sysRec = Nothing
	objConn.Close
	Set objConn = Nothing

%>
