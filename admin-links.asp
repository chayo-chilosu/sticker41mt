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
	
	func = Request.QueryString("func")
	if func = "write" then
		objConn.Execute ("INSERT INTO links (title, description, url, catid, datein, active, hits) SELECT '"_
				 & SQLEncode(Request.Form("title")) & "' AS title,'" _
				 & SQLEncode(Request.Form("description")) & "' AS description,'" _
				 & Request.Form("url") & "' AS url," & Request.Form("catid") &" AS catid, #"&date&"# AS datein, True AS active, 0 AS hits;")
	end if
	if func = "delete" then
		objConn.Execute ("DELETE FROM links WHERE linkid = "& Request.QueryString("linkid") & ";")
	end if
	if func = "update" then
		objConn.Execute ("UPDATE links SET title = '" & Request.Form("title") _
							& "', description  = '" & Request.Form("description")_
							& "', url = '" & Request.Form("url")_
							& "', catid = " & Request.Form("catid")_
							& ", active = True WHERE linkid = " & Request.QueryString("linkid") & ";")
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
    <td width="100%" bgcolor="#E6BD6A"><font face="Verdana" size="2"><b>Links Editor</b></font></td>
  </tr>

  <tr>
    <td width="100%">&nbsp;
      <p>&nbsp;<%


Set catsRec = objConn.Execute ("SELECT * FROM cats ORDER BY name ASC;")

	While NOT catsRec.EOF
		Set linkRec = ObjConn.Execute ("SELECT * FROM links WHERE catid = " & catsRec("catid") & " " & SortSQL & ";")
		
		%>
<div align="center">
  <center>
  <table border="0" width="100%" cellspacing="0" cellpadding="0" bgcolor="#E9E9E9">
    <tr>
      <td width="100%">&nbsp;<b><font face="Verdana" size="3"><%= catsRec("name")%></font></b></td>
    </tr>
  </table>
  </center>
</div>
<%
		If linkRec.BOF then
			Response.Write "<p><CENTER>No links in this category</CENTER></p>"
		end if
		While NOT linkRec.EOF
			%>
<div align="center">
  <center>
  <table border="0" width="650" cellspacing="0" cellpadding="0">
    <tr>
      <td width="486"><font face="Verdana" size="2"><b><a href="redir.asp?link=<%= linkRec("linkid")%>"><%= linkRec("title")%></a>
        -&nbsp; <%= linkRec("description")%>  </b></font><font face="Verdana" size="1">(hits: <%= linkRec("hits")%> )
        [<%= linkRec("datein")%>]</font></td>
  </center>
  </center>
      <td width="160">
        <p align="right"><font face="Verdana" size="1">&nbsp;</font><font face="Verdana" size="2"><b><a href="admin-links.asp?func=delete&amp;linkid=<%= linkRec("linkid")%>">Delete</a>
        | <a href="admin-linkedit.asp?func=<%=linkRec("linkid")%>"> Edit</a></b></font></td>
    </tr>
  </table>
</div>
  <center>
<p><font face="Verdana" size="2"><b>&nbsp;
			<%
			linkRec.MoveNext
		Wend
		catsRec.MoveNext
	Wend




%></p>
      <p>&nbsp;</b></font></center></td>
  </tr>

  <tr>
    <td width="100%" bgcolor="#E6BD6A"><font face="Verdana" size="2"><b>Add New
      Link</b></font>
    </td>
  </tr>

  <tr>
    <td width="100%">&nbsp;<form action = "admin-links.asp?func=write" method="post">
    <p align="center">
    <font face="Verdana" size="2"><b>Title:</b></font><input type = "text" size="20" name="title">&nbsp;
    <b><font face="Verdana" size="2">URL:</font></b><input type = "text" size="20" name="url" value="http://">&nbsp;
    <b><font face="Verdana" size="2">Category:</font></b><select size="1" name="catid">
        <%
        Set catsRec = objConn.Execute ("SELECT * FROM cats;")
        While Not catsRec.EOF
        Response.Write "<option value=""" & catsRec("catid") & """"

        Response.Write ">" & catsRec("name") & "</option>" & chr(13)
        catsRec.MoveNext
        Wend
        %>
     </select><br>
    &nbsp;<textarea rows="2" cols="48" name="description"></textarea>&nbsp; <br>
 <input type="submit" value="Add Link" name="submit">
    </form>
    </td>
  </tr>
</table>
</div>
</body>
<%
	objConn.Close
	Set linkRec = Nothing
	Set catsRec = Nothing

%>
</html>
