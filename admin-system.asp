<!-- #INCLUDE FILE="connection.inc" -->
<%

	Dim addlinkswoa
	Dim func

	Set sysRec = Server.CreateObject("ADODB.Recordset")	
	Set objConn = Server.CreateObject ("ADODB.Connection")
	objConn.Open strConnect	
	
	func = Request.QueryString("func")

	Set sysRec = objConn.Execute ("SELECT * FROM system ")	
	
	'SECURITY--------
	login = sysRec("user")
	pass = sysRec("pass")
	If Request.Cookies("linkmax2login")("login") = "" AND Request.Cookies("linkmax2login")("pass") = "" then
		Response.Redirect "passcheck.asp"
	End If
	'----------------

	if Request.Form("addlinkswoa") then
		addlinkswoa = True
	else
		addlinkswoa = False
	end if

	if func = "write" then
	
		SQLstr = "UPDATE system SET  newcutoff = "& Request.Form("newcutoff")_		
						 &", defsort = " & Request.Form("defsort")_ 
						 &", homeurl = '" & Server.HTMLencode(Request.Form("homeurl"))_
						 &"', pass = '" & Server.HTMLencode(Request.Form("pass"))_
						 &"', user = '" & Server.HTMLencode(Request.Form("user"))_
						 &"', addlinkswoa = " & addlinkswoa & ";"
		objConn.Execute (SQLstr)
	end if
	Set sysRec = objConn.Execute ("SELECT * FROM system ")	
	defsort = sysRec("defsort")



%>
<html>

<head>
<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">
<title></title>
</head>

<body bgcolor="#FFFFFF" text="#000000" topmargin="0" leftmargin="0">
<form action="admin-system.asp?func=write" method="post">
<table border="1" width="100%" bordercolor="#FF8C40" cellspacing="0" cellpadding="0">
  <tr>
    <td width="100%" bgcolor="#E6BD6A">&nbsp;<font face="Verdana" size="2"><b>SYSTEM
      SETUP</b></font></td>
  </tr>
  <tr>
    <td width="100%">
      <table border="0" width="100%" cellspacing="0" cellpadding="0">
        <tr>
          <td width="50%">
            <p align="right"><font face="Verdana" size="2"><b>Add Links Without
            Approval:&nbsp;&nbsp;</b></font></td>
          <td width="50%"><input type="checkbox" name="addlinkswoa" value="True" <%if sysRec("addlinkswoa") then Response.Write "Checked" end if %>></td>
        </tr>
        <tr>
          <td width="50%">
            <p align="right"><font face="Verdana" size="2"><b>Sort Order:&nbsp;&nbsp;</b></font></td>
          <td width="50%"><select size="1" name="defsort">
        <option value="0" <% if defsort = 0 then Response.Write "selected" end if %>>No
        Sort</option>
        <option value="1" <% if defsort = 1 then Response.Write "selected" end if %>>Alphabetical
        A-Z</option>
        <option value="2" <% if defsort = 2 then Response.Write "selected" end if %>>Alphabetical
        Z-A</option>
        <option value="3" <% if defsort = 3 then Response.Write "selected" end if %>>Newest
        to Oldest</option>
        <option value="4" <% if defsort = 4 then Response.Write "selected" end if %>>Oldest
        to Newest</option>
      </select></td>
        </tr>
        <tr>
          <td width="50%">
            <p align="right"><font face="Verdana" size="2"><b>Home Page URL:&nbsp;&nbsp;</b></font></td>
          <td width="50%"><input type="text" name="homeurl" size="31" value="<%= sysRec("homeurl")%>"></td>
        </tr>
        <tr>
          <td width="50%">
            <p align="right"><font face="Verdana" size="2"><b>New Link Cutoff:&nbsp;&nbsp;</b></font></td>
          <td width="50%"><input type="text" name="newcutoff" size="6" value="<%= sysRec("newcutoff")%>"><font face="Verdana" size="2"><b>days</b></font></td>
        </tr>
        <tr>
          <td width="50%">
            <p align="right"><font face="Verdana" size="2"><b>User Name:&nbsp;&nbsp;</b></font></td>
          <td width="50%"><input type="text" name="user" size="31" value="<%= sysRec("user")%>"></td>
        </tr>
        <tr>
          <td width="50%">
            <p align="right"><font face="Verdana" size="2"><b>Password:&nbsp;&nbsp;</b></font></td>
          <td width="50%"><input type="password" name="pass" size="31" value="<%= sysRec("pass")%>">&nbsp;</td>
        </tr>
      </table>
    </td>
  </tr>
</table>
<table border="0" width="100%" cellspacing="0" cellpadding="0">
  <tr>
    <td width="50%">&nbsp;<font face="Verdana" size="2" color="#FF0000"><b><%
  if func = "write" then
  	Response.write "This information has been saved"
  end if
  %></b></font></td>
    <td width="50%">
      <p align="right">
<input type="submit" name="submit" value="save">

    </td>
  </tr>
</table>

</form>
</body>

</html>
