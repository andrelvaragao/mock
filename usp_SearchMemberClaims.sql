CREATE PROCEDURE dbo.usp_SearchMemberClaims
    @SearchName NVARCHAR(100),
    @Status     VARCHAR(20) = NULL,
    @SortColumn VARCHAR(30) = 'FullName'
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @SQL NVARCHAR(MAX);

    SET @SQL = N'
        SELECT MemberID, FullName, SSN_Last4, PlanType, Notes
        FROM dbo.Members
        WHERE FullName LIKE ''%' + @SearchName + '%''';

    IF @Status IS NOT NULL AND LEN(@Status) > 0
    BEGIN
        SET @SQL = @SQL + N' AND AccountStatus = ''' + @Status + '''';
    END

    SET @SQL = @SQL + N' ORDER BY ' + @SortColumn + N' ASC;';

    EXEC(@SQL);
END;
GO