using A1.Core.Common;

namespace A1.Data;

/// <summary>
/// The default warehouse of the settings screen. Every query that looks products up is limited to it, as in
/// VB6; when none is chosen there is no limit.
/// </summary>
internal static class DefaultWarehouse
{
    /// <summary>Added to a query on estoqueproduto or estoquekardex, with the parameter @warehouse.</summary>
    public const string Condition = " AND (@warehouse = 0 OR Deposito = @warehouse)";

    public static (string Name, object? Value) Parameter(Database database, Session session) =>
        ("@warehouse", database.Query(
            "SELECT EstoqueDepositoPadrao FROM configuracoes WHERE Id_Empresa = @company",
            r => r.Number("EstoqueDepositoPadrao"), ("@company", session.CompanyId)).FirstOrDefault());
}
