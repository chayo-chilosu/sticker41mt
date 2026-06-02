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

	Dim linkRec
	Dim catsRec
	Dim sysRec
	Dim active

	Dim homeurl
	Dim func 
	Dim error
	
	error = ""
	
	Set linkRec = Server.CreateObject("ADODB.Recordset")
	Set catsRec = Server.CreateObject("ADODB.Recordset")
	Set sysRec = Server.CreateObject("ADODB.Recordset")
	Set objConn = Server.CreateObject ("ADODB.Connection")
	
	objConn.Open strConnect
	
	Set sysRec = objConn.Execute ("SELECT * FROM system ;")
	active = sysRec("addlinkswoa")
	homeurl = sysRec("homeurl")
	Set sysRec = Nothing

	func = Request.QueryString("func")
	if func = "write" then
		Set linkRec = objConn.Execute ("SELECT * FROM links WHERE url = '"& Request.Form("url") & "';")
		if linkRec.BOF then
		sqlstr = "INSERT INTO links (title, description, url, catid, datein, active, hits) SELECT '"_
				 & SQLEncode(Request.Form("title")) & "' AS title,'" _
				 & SQLEncode(Request.Form("description")) & "' AS description,'" _
				 & Request.Form("url") & "' AS url," & Request.Form("catid") &" AS catid, #"&date&"# AS datein, "& active &" AS active, 0 AS hits;"


	objConn.Execute (sqlstr)

		 
				 
		else
			error = "This link already exists in our database"
		end if
	end if
	
	objConn.Close
	Set linkRec = Nothing
	Set catsRec = Nothing
	
%>

<html>

<head>
<meta http-equiv="Content-Language" content="en-us">
<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">

<title></title>
</head>

<body bgcolor="#FFFFFF" text="#000000">
<!-- #INCLUDE FILE="top.inc" -->
<div align="center">
  <center>
  <table border="0" width="650" cellspacing="0" cellpadding="0">
    <tr>
      <td width="100%">&nbsp;<p>&nbsp;</p>
        <p><font face="Verdana" size="2"><b>&nbsp;<%if error = "" then
        Response.Write "Thank you for adding you link.<BR>"
        	if active then
        		%>Click <a href="default.asp"> here</a> to view it now.<%
        	else 
        		%><br>
        You will be able to view it when it's approved.<%
        	end if
        else
        	Response.Write error
        end if%></b></font></p>
        <p>&nbsp;</p>
        <p>&nbsp;</td>
    </tr>
  </table>
  </center>
</div>
<!-- #INCLUDE FILE="bottom.inc" -->
</body>

</html>
