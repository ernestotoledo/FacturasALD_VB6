namespace FacturasALD.WinForms.Services;

public static class LegacyCipher
{
    public static string EncryptString(string userKey, string text, byte action)
    {
        const byte Encrypt = 1;
        const byte Decrypt = 2;

        var userKeyAscii = userKey.Select(c => (int)c).ToArray();
        var textAscii = text.Select(c => (int)c).ToArray();

        var n = userKeyAscii.Length;
        var j = 0;
        var output = new char[textAscii.Length];

        for (var i = 0; i < textAscii.Length; i++)
        {
            // Réplica literal del VB6: j = IIf(j + 1 >= n, 1, j + 1)
            j = (j + 1 >= n) ? 1 : j + 1;
            var keyValue = userKeyAscii[j - 1];

            var temp = action switch
            {
                Encrypt => textAscii[i] + keyValue,
                Decrypt => textAscii[i] - keyValue,
                _ => throw new ArgumentOutOfRangeException(nameof(action), "Acción no soportada.")
            };

            if (action == Encrypt && temp > 255)
            {
                temp -= 255;
            }

            if (action == Decrypt && temp < 0)
            {
                temp += 255;
            }

            output[i] = (char)temp;
        }

        return new string(output);
    }
}
