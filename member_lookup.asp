<%
Option Explicit

Dim conn, rs, sql, memberId, searchName, statusFilter
memberId = Request.QueryString("id")
searchName = Request.Form("member_name")
statusFilter = Request.Cookies("last_status")

Set conn = Server.CreateObject("ADODB.Connection")
conn.Open Application("ConnString")

If Len(memberId) > 0 Then
    sql = "SELECT MemberID, FullName, SSN_Last4, PlanType, Notes FROM Members WHERE MemberID = " & memberId
    Set rs = conn.Execute(sql)
Else
    sql = "EXEC dbo.usp_SearchMemberClaims @SearchName = '" & searchName & "', @Status = '" & statusFilter & "'"
    Set rs = conn.Execute(sql)
End If
%>
<!DOCTYPE html>
<html>
<head>
    <title>Member Lookup</title>
</head>
<body>
    <h2>Search Results for: <%= searchName %></h2>
    <div id="filter-banner" data-status="<%= statusFilter %>"></div>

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
                <td><%= rs("MemberID") %></td>
                <td><a href="profile.asp?id=<%= rs("MemberID") %>"><%= rs("FullName") %></a></td>
                <td><%= rs("SSN_Last4") %></td>
                <td><%= rs("PlanType") %></td>
                <td><%= rs("Notes") %></td>
            </tr>
            <%
                rs.MoveNext
            Loop
            %>
        </table>
    <% Else %>
        <p>No records found for ID <%= memberId %>.</p>
    <% End If %>

    <script>
        var lastSearch = "<%= searchName %>";
        console.log("Searched for:", lastSearch);
    </script>
</body>
</html>
<%
If IsObject(rs) Then
    If rs.State = 1 Then rs.Close
    Set rs = Nothing
End If
If IsObject(conn) Then
    If conn.State = 1 Then conn.Close
    Set conn = Nothing
End If
%>