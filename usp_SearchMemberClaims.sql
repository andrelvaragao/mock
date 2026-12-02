CREATE PROCEDURE dbo.usp_SearchMemberClaims
    @SearchName NVARCHAR(100),
    @Status     VARCHAR(20) = NULL,
    @SortColumn VARCHAR(30) = 'FullName'
AS
BEGIN
    SET NOCOUNT ON;

    -- Whitelist permitted sort columns to prevent ORDER BY injection
    IF @SortColumn NOT IN ('FullName', 'MemberID', 'PlanType', 'AccountStatus')
    BEGIN
        RAISERROR('Invalid sort column.', 16, 1);
        RETURN;
    END

    DECLARE @SQL NVARCHAR(MAX);
    DECLARE @Params NVARCHAR(200);

    SET @SQL = N'
        SELECT MemberID, FullName, SSN_Last4, PlanType, Notes
        FROM dbo.Members
        WHERE FullName LIKE N''%'' + @SearchName + ''%''';

    IF @Status IS NOT NULL AND LEN(@Status) > 0
    BEGIN
        SET @SQL = @SQL + N' AND AccountStatus = @Status';
    END

    -- @SortColumn is whitelisted above; safe to interpolate
    SET @SQL = @SQL + N' ORDER BY ' + @SortColumn + N' ASC;';

    SET @Params = N'@SearchName NVARCHAR(100), @Status VARCHAR(20)';

    EXEC sp_executesql @SQL, @Params, @SearchName = @SearchName, @Status = @Status;
END;
GO
