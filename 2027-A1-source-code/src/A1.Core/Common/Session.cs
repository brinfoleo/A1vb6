namespace A1.Core.Common;

/// <summary>Who is using the application.</summary>
public sealed record Session(int CompanyId, int UserId);

/// <summary>Rights over a screen, as set in the legacy access manager.</summary>
public sealed record Permissions(bool Create, bool Edit, bool Delete, bool Print, bool View)
{
    public static Permissions None { get; } = new(false, false, false, false, false);

    /// <summary>Reads the legacy flag string: one "1" or "0" each for new, edit, delete, print and view.</summary>
    public static Permissions Parse(string flags)
    {
        bool Has(int index) => index < flags.Length && flags[index] == '1';
        return new Permissions(Has(0), Has(1), Has(2), Has(3), Has(4));
    }
}

public interface IPermissionRepository
{
    Permissions For(string legacyFormName);
}

public interface IAuditLog
{
    void RecordDeletion(string description);
}
