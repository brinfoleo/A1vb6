using A1.Core.Common;

namespace A1.Data;

public sealed class PermissionRepository(Database database, Session session) : IPermissionRepository
{
    public Permissions For(string legacyFormName)
    {
        var flags = database.Query(
            """
            SELECT a.Permissao
            FROM usugerenciadoracessos a
            JOIN usugerenciador u ON a.GrupoId = u.Usu_Grupo
            WHERE a.Id_Empresa = @company AND a.Formulario = @form AND u.Id = @user
            """,
            row => row.Text("Permissao"),
            ("@company", session.CompanyId), ("@form", legacyFormName), ("@user", session.UserId));

        return flags.Count == 0 ? Permissions.None : Permissions.Parse(flags[0]);
    }
}
