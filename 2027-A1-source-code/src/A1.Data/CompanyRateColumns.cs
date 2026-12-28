using A1.Core.Invoicing;

namespace A1.Data;

/// <summary>
/// The IBS and CBS percentages of the company register, which the VB6 database does not have. The columns are
/// added when they are missing; being optional, they do not affect VB6.
/// </summary>
public sealed class CompanyRateColumns(Database database)
{
    public void Ensure()
    {
        foreach (var column in new[] { IbsCbsRates.StateColumn, IbsCbsRates.CityColumn, IbsCbsRates.CbsColumn })
        {
            var exists = database.Query(
                "SELECT 1 FROM information_schema.COLUMNS WHERE TABLE_SCHEMA = DATABASE() " +
                "AND TABLE_NAME = 'empresas' AND COLUMN_NAME = @column",
                _ => true, ("@column", column)).Count > 0;
            if (!exists)
            {
                // The name is one of the constants above.
                database.Execute($"ALTER TABLE empresas ADD COLUMN {column} VARCHAR(10) NULL");
            }
        }
    }
}
