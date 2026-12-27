using A1.Core.Users;

namespace A1.Data;

/// <summary>
/// Users of the legacy application. It keeps passwords as plain text and both applications read the
/// same table, so they stay that way until the VB6 application is retired.
/// </summary>
public sealed class UserRepository(Database database) : IUserRepository
{
    public IReadOnlyList<Company> Companies() => database.Query(
        "SELECT Id, CNPJ, Nome FROM empresas ORDER BY Id",
        row => new Company(row.Number("Id"), row.Text("CNPJ"), row.Text("Nome")));

    public SignedInUser? Authenticate(int companyId, string login, string password) => database.Query(
        "SELECT Id, Usu_TrocaSenha FROM usugerenciador WHERE Id_Empresa = @company AND Usu_Login = @login AND Usu_Senha = @password",
        row => new SignedInUser(row.Number("Id"), row.Number("Usu_TrocaSenha") == 1),
        ("@company", companyId), ("@login", login), ("@password", password)).FirstOrDefault();

    public bool ChangePassword(int companyId, int userId, string oldPassword, string newPassword)
    {
        var matches = database.Query(
            "SELECT Usu_Senha FROM usugerenciador WHERE Id_Empresa = @company AND Id = @user",
            row => row.Text("Usu_Senha"),
            ("@company", companyId), ("@user", userId));
        if (matches.Count == 0 || matches[0] != oldPassword)
        {
            return false;
        }

        database.Execute(
            "UPDATE usugerenciador SET Usu_Senha = @password, Usu_TrocaSenha = 0 WHERE Id_Empresa = @company AND Id = @user",
            ("@password", newPassword), ("@company", companyId), ("@user", userId));
        return true;
    }
}
