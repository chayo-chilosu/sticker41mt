<!-- #INCLUDE FILE="connection.inc" -->
<%

	Function SQLEncode(sValue)
		Position = InStr(sValue, "'")
		Do While Position > 0
			sValue = Mid(sValue, 1, Position) & Mid(sValue, Position)
			Position = InStr(Position + 2, sValue, "'")
		Loop
		SQLEncode = Server.HTMLEncode(sValue)
	End Function

	Dim func
	
	Set catsRec = Server.CreateObject("ADODB.Recordset")
	Set linksRec = Server.CreateObject("ADODB.Recordset")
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
	
	if func = "write" then
		objConn.Execute ("INSERT INTO cats ( name ) SELECT '" & SQLEncode(Request.Form("name")) & "' AS name;")
	end if
	if func = "update" then
		objConn.Execute ("UPDATE cats SET name = '" & SQLEncode(Request.Form("name")) & "' WHERE catid = " & Request.QueryString("catid") &";")
	end if
	if func = "delete" then
		objConn.Execute ("DELETE FROM cats WHERE catid=" & Request.QueryString("catid") &";")
	end if

%>
<html>

<head>
<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">
<title></title>
</head>

<body bgcolor="#FFFFFF" text="#000000" topmargin="0" leftmargin="0">


<div align="center">
  <center>
  <table border="1" width="600" bordercolor="#FF8C40" cellspacing="0" cellpadding="0">
    <tr>
      <td width="100%" bgcolor="#E6BD6A"><font face="Verdana" size="2"><b>Category Editor</b></font></td>
    </tr>
    <tr>
      <td width="100%">&nbsp;<%
      Set catsRec = objConn.Execute ("SELECT * FROM cats ORDER BY name ASC;")
      While NOT catsRec.EOF 
      	%>
        <table border="0" width="100%" cellspacing="0" cellpadding="0">
          <tr>
            <td width="80%"><font face="Verdana" size="2"><b><%= catsRec("name")%></b></font></td>
  </center>
          <td width="20%">
            <p align="right"><font face="Verdana" size="2"><b>&nbsp; <%
            Set linksRec = objConn.Execute ("SELECT * FROM links WHERE catid=" & catsRec("catid") &";")
            if linksRec.BOF then
            	Response.Write "<a href=""admin-cats.asp?func=delete&catid=" & catsRec("catid") & """> Delete </a>"
            else
            	Response.Write "Delete"
            end if
            
            %> | <a href="admin-catedit.asp?func=<%= catsRec("catid")%>">
            Edit</a>&nbsp; </b></font></td>
        </tr>
      </table>
  <center>
  <p><%
      
      
      	catsRec.MoveNext
      Wend
      
      Set sysRec = Nothing
      Set catsRec = Nothing
      objConn.Close
      Set objConn = Nothing
      
      %><br>
  <font face="Verdana" size="1" color="#FF6600"><b>Categories with links cannot
  be deleted.</b></font></p>
      </center>
      </td>
    </tr>
  <tr>
      <td width="100%"><form action="admin-cats.asp?func=write" method="post">
  <p align="center"><font face="Verdana" size="2"><b>&nbsp;<br>
  Add New Category:</b></font><input type="text" size="40" name="name">
<input type="submit" name="submit"></p>
        </form>
      </td>
  </tr>
  </table>
</div>


</body>

</html>
