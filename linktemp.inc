<div align="center">
  <center>
  <table border="0" width="600" cellspacing="0" cellpadding="0">
    <tr>
      <td width="50%" bgcolor="#F8F9EC"><font face="Verdana" size="2"><b>&nbsp;</b><a href="redir.asp?link=<%= linkRec("linkid")%>"><b><%= linkRec("title")%></b></a>&nbsp</font>  <%
        if (date - linkRec("datein")) < newcutoff then
        	Response.Write "<img border=""0"" src=""images/new1.gif"" align=""absmiddle"">"
        end if        
        %>&nbsp;</td>
  </center>
      <td width="50%" bgcolor="#F8F9EC">
        <p align="right"><font face="Verdana" size="2"><b>&nbsp;&nbsp;</b></font><font face="Verdana" size="1">(hits: <%= linkRec("hits")%> )
        [<%= linkRec("datein")%>]</font></td>
    </tr>
  <center>
    <tr>
      <td width="100%" colspan="2" bgcolor="#F8F9EC"><font face="Verdana" size="2"> <%= linkRec("description")%>  </font></td>
    </tr>
  </table>
  </center>
</div>
<div align="center">
  <center>
  <table border="0" width="600" cellspacing="5" cellpadding="0">
    <tr>
      <td width="100%" bgcolor="#7051AE"><img border="0" src="../asplink/admin/images/trans-emp.gif" width="1" height="2"></td>
    </tr>
  </table>
  </center>
</div>