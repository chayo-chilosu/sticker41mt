<!-- #INCLUDE FILE="connection.inc" -->
<%


	Dim linkRec
	Dim catsRec
	Dim sysRec
	Dim newcutoff
	Dim pagesize
	Dim SortOrder
	Dim defsort
	Dim homeurl
	Dim SortSQL
	
	Set linkRec = Server.CreateObject("ADODB.Recordset")
	Set catsRec = Server.CreateObject("ADODB.Recordset")
	Set sysRec = Server.CreateObject("ADODB.Recordset")
	Set objConn = Server.CreateObject ("ADODB.Connection")
	
	objConn.Open strConnect
	Set sysRec = objConn.Execute ("SELECT * FROM system ;")


	SortOrder = sysRec("defsort")
	homeurl = sysRec("homeurl")
	newcutoff = sysRec("newcutoff")
	pagesize = sysRec("linksperpage")
	defsort = sysRec("defsort")
	Set sysRec = Nothing
	
	SELECT Case defsort
		Case 0 
			SortSQL = ""
		Case 1
			SortSQL = "ORDER BY title ASC"
		Case 2
			SortSQL = "ORDER BY title DESC"		
		Case 3
			SortSQL = "ORDER BY datein DESC"
		Case 4
			SortSQL = "ORDER BY datein ASC"		
	End SELECT
	
%>
<html>

<head>
<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">
<title></title>
</head>

<body bgcolor="#FFFFFF" text="#000000">


<!-- #INCLUDE FILE="top.inc" -->
<%


Set catsRec = objConn.Execute ("SELECT * FROM cats ORDER BY name ASC;")

	While NOT catsRec.EOF
		Set linkRec = ObjConn.Execute ("SELECT * FROM links WHERE catid = " & catsRec("catid") & " AND active = True " & SortSQL & ";")
		
		%>
<div align="center">
  <center>
  <table border="0" width="620" cellspacing="5" cellpadding="0">
    <tr>
      <td width="100%" bgcolor="#E9E9E9">
        <table border="0" width="100%" cellspacing="0" cellpadding="0">
          <tr>
            <td width="100%" bgcolor="#7051AE"><font face="Verdana" size="2"><img border="0" src="images/trans-emp.gif" width="1" height="2"></font></td>
          </tr>
          <tr>
            <td width="100%"><b><font size="2" face="Verdana">&nbsp;&nbsp;&nbsp;
              <%= catsRec("name")%></font></b></td>
          </tr>
          <tr>
            <td width="100%" bgcolor="#7051AE"><font face="Verdana" size="2"><img border="0" src="images/trans-emp.gif" width="1" height="2"></font></td>
          </tr>
        </table>
      </td>
    </tr>
  </table>
  </center>
</div><%
		If linkRec.BOF then
			Response.Write "<CENTER>No links in this category</CENTER>"
		end if
		While NOT linkRec.EOF
			%><!-- #INCLUDE FILE="linktemp.inc"--><%
			linkRec.MoveNext
		Wend
		catsRec.MoveNext
	Wend
	objConn.Close
	Set linkRec = Nothing
	Set catsRec = Nothing
%>
<!-- #INCLUDE FILE="bottom.inc" -->
</body>
</html>
