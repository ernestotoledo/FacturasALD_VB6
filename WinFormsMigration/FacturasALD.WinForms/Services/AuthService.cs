using System.Data;
using Microsoft.Data.SqlClient;
using FacturasALD.WinForms.Models;

namespace FacturasALD.WinForms.Services;

public sealed class AuthService : IDisposable
{
    private readonly SqlConnection _connection;

    public AuthService(string connectionString)
    {
        _connection = new SqlConnection(connectionString);
        _connection.Open();
    }

    public UserInfo? Login(string usuario, string pwd)
    {
        var pwdLower = LegacyCipher.EncryptString("scn1004", pwd.ToLowerInvariant(), 1);
        var pwdUpper = LegacyCipher.EncryptString("scn1004", pwd.ToUpperInvariant(), 1);

        const string sql = """
            SELECT IDUSUARIO, NOMBRE, APELLIDOS, ACTIVO
            FROM USUARIOS
            WHERE USUARIO = @usuario
              AND (CLAVE = @pwdLower OR CLAVE = @pwdUpper)
            """;

        using var cmd = new SqlCommand(sql, _connection);
        cmd.Parameters.Add(new SqlParameter("@usuario", SqlDbType.VarChar, 50) { Value = usuario });
        cmd.Parameters.Add(new SqlParameter("@pwdLower", SqlDbType.VarChar, 128) { Value = pwdLower });
        cmd.Parameters.Add(new SqlParameter("@pwdUpper", SqlDbType.VarChar, 128) { Value = pwdUpper });

        using var reader = cmd.ExecuteReader();
        if (!reader.Read())
        {
            return null;
        }

        var id = Convert.ToInt32(reader["IDUSUARIO"]);
        var nombre = Convert.ToString(reader["NOMBRE"]) ?? string.Empty;
        var apellidos = Convert.ToString(reader["APELLIDOS"]) ?? string.Empty;
        var activo = Convert.ToInt32(reader["ACTIVO"]) != 0;

        return new UserInfo(id, $"{nombre} {apellidos}".Trim(), activo);
    }

    public bool CambiarPassword(string usuario, string pwdActual, string pwdNueva)
    {
        var actual = LegacyCipher.EncryptString("scn1004", pwdActual, 1);
        var nueva = LegacyCipher.EncryptString("scn1004", pwdNueva, 1);

        const string sql = """
            UPDATE USUARIOS
            SET CLAVE = @nueva
            WHERE USUARIO = @usuario
              AND CLAVE = @actual
            """;

        using var cmd = new SqlCommand(sql, _connection);
        cmd.Parameters.Add(new SqlParameter("@nueva", SqlDbType.VarChar, 128) { Value = nueva });
        cmd.Parameters.Add(new SqlParameter("@usuario", SqlDbType.VarChar, 50) { Value = usuario });
        cmd.Parameters.Add(new SqlParameter("@actual", SqlDbType.VarChar, 128) { Value = actual });

        return cmd.ExecuteNonQuery() > 0;
    }

    public void Dispose() => _connection.Dispose();
}
