<!-- #INCLUDE FILE="connection.inc" -->
<%
	Dim func
	Dim catid
	
	Set catsRec = Server.CreateObject("ADODB.Recordset")
	Set objConn = Server.CreateObject ("ADODB.Connection")
	
	objConn.Open strConnect
	func = Request.QueryString("func")

	
%>

<html>

<head>
<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">
<title></title>
</head>

<body bgcolor="#FFFFFF" text="#000000">
<!-- #INCLUDE FILE="top.inc" -->
<div align="center">
  <center>
  <table border="0" width="650" cellspacing="0" cellpadding="0">
    <tr>
      <td width="100%">&nbsp;<form action = "addlinkexec.asp?func=write" method="post">
    <table border="0" width="100%" cellspacing="0" cellpadding="0">
      <tr>
        <td width="25%">
          <p align="right">
    <font face="Verdana" size="2"><b>Title:</b></font>&nbsp;</td>
        <td width="75%">&nbsp;<input type = "text" size="20" name="title"></td>
      </tr>
      <tr>
        <td width="25%">
          <p align="right"><b><font face="Verdana" size="2">URL:</font></b></td>
        <td width="75%">&nbsp;<input type = "text" size="20" name="url" value="http://"></td>
      </tr>
      <tr>
        <td width="25%">
          <p align="right"><b><font face="Verdana" size="2">Category:</font></b></td>
        <td width="75%">&nbsp;<select size="1" name="catid">
        <%
        Set catsRec = objConn.Execute ("SELECT * FROM cats;")
        While Not catsRec.EOF
        Response.Write "<option value=""" & catsRec("catid") & """"
			if func = catsRec("catid") then
				Response.Write "selected"
			end if
        Response.Write ">" & catsRec("name") & "</option>" & chr(13)
        catsRec.MoveNext
        Wend
        %>
     </select></td>
      </tr>
      <tr>
        <td width="25%">
          <p align="right"><font face="Verdana" size="2"><b>Description:</b></font></td>
        <td width="75%">&nbsp;<textarea rows="2" cols="48" name="description"></textarea></td>
      </tr>
    </table>
    <p align="center">
 <input type="submit" value="Add Link" name="submit">
    </form>
        <p>&nbsp;</td>
    </tr>
  </table>
  </center>
</div>
<!-- #INCLUDE FILE="bottom.inc" -->
</body>

</html>
