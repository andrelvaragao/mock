<%
Option Explicit

Dim conn, rs, cmd, memberId, searchName, statusFilter
memberId = Request.QueryString("id")
searchName = Request.Form("member_name")
statusFilter = Request.Cookies("last_status")

Set conn = Server.CreateObject("ADODB.Connection")
conn.Open Application("ConnString")

If Len(memberId) > 0 Then
    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandType = 1 ' adCmdText
    cmd.CommandText = "SELECT MemberID, FullName, SSN_Last4, PlanType, Notes FROM Members WHERE MemberID = ?"
    cmd.Parameters.Append cmd.CreateParameter("@MemberID", 3, 1, , memberId) ' adInteger, adParamInput
    Set rs = cmd.Execute
Else
    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandType = 1 ' adCmdText
    cmd.CommandText = "EXEC dbo.usp_SearchMemberClaims @SearchName = ?, @Status = ?"
    cmd.Parameters.Append cmd.CreateParameter("@SearchName", 202, 1, 100, searchName) ' adVarWChar, adParamInput
    cmd.Parameters.Append cmd.CreateParameter("@Status",     202, 1,  20, statusFilter) ' adVarWChar, adParamInput
    Set rs = cmd.Execute
End If
%>
<!DOCTYPE html>
<html>
<head>
    <title>Member Lookup</title>
</head>
<body>
    <h2>Search Results for: <%= Server.HTMLEncode(searchName & "") %></h2>
    <div id="filter-banner" data-status="<%= Server.HTMLEncode(statusFilter & "") %>"></div>

    <% If Not rs.EOF Then %>
        <table border="1">
            <tr>
                <th>ID</th>
                <th>Member Name</th>
                <th>SSN (Last 4)</th>
                <th>Plan</th>
                <th>Notes</th>
            </tr>
            <% Do While Not rs.EOF %>
            <tr>
                <td><%= Server.HTMLEncode(rs("MemberID") & "") %></td>
                <td><a href="profile.asp?id=<%= Server.HTMLEncode(rs("MemberID") & "") %>"><%= Server.HTMLEncode(rs("FullName") & "") %></a></td>
                <td><%= Server.HTMLEncode(rs("SSN_Last4") & "") %></td>
                <td><%= Server.HTMLEncode(rs("PlanType") & "") %></td>
                <td><%= Server.HTMLEncode(rs("Notes") & "") %></td>
            </tr>
            <%
                rs.MoveNext
            Loop
            %>
        </table>
    <% Else %>
        <p>No records found for ID <%= Server.HTMLEncode(memberId & "") %>.</p>
    <% End If %>

    <div id="last-search-data" data-value="<%= Server.HTMLEncode(searchName & "") %>"></div>
    <script>
        var lastSearch = document.getElementById("last-search-data").getAttribute("data-value");
        console.log("Searched for:", lastSearch);
    </script>
</body>
</html>
<%
If IsObject(rs) Then
    If rs.State = 1 Then rs.Close
    Set rs = Nothing
End If
If IsObject(cmd) Then Set cmd = Nothing
If IsObject(conn) Then
    If conn.State = 1 Then conn.Close
    Set conn = Nothing
End If
%>
