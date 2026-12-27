namespace A1.Core.Users;

public sealed record Company(int Id, string TaxId, string Name)
{
    public override string ToString() => $"{Id:00} - {TaxId} - {Name}";
}

public sealed record SignedInUser(int Id, bool MustChangePassword);

public interface IUserRepository
{
    IReadOnlyList<Company> Companies();

    /// <summary>Returns the user, or null when the login and password do not match.</summary>
    SignedInUser? Authenticate(int companyId, string login, string password);

    /// <summary>Returns false when the old password is wrong.</summary>
    bool ChangePassword(int companyId, int userId, string oldPassword, string newPassword);
}
