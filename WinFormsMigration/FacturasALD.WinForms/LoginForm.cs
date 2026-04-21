using FacturasALD.WinForms.Services;

namespace FacturasALD.WinForms;

public sealed class LoginForm : Form
{
    private readonly AuthService _authService;

    private readonly TextBox _txtUsuario = new() { Width = 180 };
    private readonly TextBox _txtPwd = new() { Width = 180, UseSystemPasswordChar = true };
    private readonly TextBox _txtNuePass = new() { Width = 180, UseSystemPasswordChar = true, Enabled = false };
    private readonly TextBox _txtNuePass2 = new() { Width = 180, UseSystemPasswordChar = true, Enabled = false };
    private readonly Button _btnAceptar = new() { Text = "Entrar", Width = 120 };
    private readonly Button _btnCambiar = new() { Text = "Cambiar contraseña", Width = 150 };
    private readonly Button _btnGuardar = new() { Text = "Guardar contraseña", Width = 150, Enabled = false };
    private readonly Label _lblEstado = new() { AutoSize = true };

    private int _intentos;

    public LoginForm(AuthService authService)
    {
        _authService = authService;

        Text = "Indexación Facturas ALD";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        StartPosition = FormStartPosition.CenterScreen;
        Width = 560;
        Height = 280;

        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 6,
            Padding = new Padding(16)
        };

        layout.Controls.Add(new Label { Text = "Usuario", AutoSize = true }, 0, 0);
        layout.Controls.Add(_txtUsuario, 1, 0);

        layout.Controls.Add(new Label { Text = "Password", AutoSize = true }, 0, 1);
        layout.Controls.Add(_txtPwd, 1, 1);

        layout.Controls.Add(new Label { Text = "Nuevo password", AutoSize = true }, 0, 2);
        layout.Controls.Add(_txtNuePass, 1, 2);

        layout.Controls.Add(new Label { Text = "Repite password", AutoSize = true }, 0, 3);
        layout.Controls.Add(_txtNuePass2, 1, 3);

        var flow = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.LeftToRight };
        flow.Controls.Add(_btnAceptar);
        flow.Controls.Add(_btnCambiar);
        flow.Controls.Add(_btnGuardar);
        layout.Controls.Add(flow, 1, 4);

        layout.Controls.Add(_lblEstado, 1, 5);

        Controls.Add(layout);

        Load += (_, _) =>
        {
            _txtUsuario.Text = LocalPreferences.GetUltimoUsuario();
            if (string.IsNullOrWhiteSpace(_txtUsuario.Text))
            {
                _txtUsuario.Focus();
            }
            else
            {
                _txtPwd.Focus();
            }
        };

        _txtPwd.KeyPress += (_, e) =>
        {
            if (e.KeyChar == (char)Keys.Enter)
            {
                e.Handled = true;
                HacerLogin();
            }
        };

        _btnAceptar.Click += (_, _) => HacerLogin();
        _btnCambiar.Click += (_, _) => HabilitarCambioPassword();
        _btnGuardar.Click += (_, _) => GuardarNuevoPassword();
    }

    private void HacerLogin()
    {
        if (string.IsNullOrWhiteSpace(_txtUsuario.Text) || string.IsNullOrWhiteSpace(_txtPwd.Text))
        {
            MessageBox.Show("Debe indicar usuario y password.", "Validación", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        var user = _authService.Login(_txtUsuario.Text.Trim(), _txtPwd.Text);
        if (user is null)
        {
            _intentos++;
            if (_intentos >= 3)
            {
                MessageBox.Show("Tras tres identificaciones incorrectas la aplicación se cierra automáticamente.", "Intentos agotados", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                Close();
                return;
            }

            MessageBox.Show("Identificación errónea, introduzca de nuevo los datos.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            _txtPwd.Clear();
            _txtPwd.Focus();
            return;
        }

        if (!user.Activo)
        {
            MessageBox.Show("No puede entrar al sistema porque figura como inactivo.", "Acceso denegado", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            return;
        }

        LocalPreferences.SaveUltimoUsuario(_txtUsuario.Text.Trim());

        _lblEstado.Text = $"Bienvenido/a {user.NombreCompleto}";
        DialogResult = DialogResult.OK;
        Close();
    }

    private void HabilitarCambioPassword()
    {
        _txtNuePass.Enabled = true;
        _txtNuePass2.Enabled = true;
        _btnGuardar.Enabled = true;
        _txtNuePass.Focus();
    }

    private void GuardarNuevoPassword()
    {
        if (string.IsNullOrWhiteSpace(_txtUsuario.Text) || string.IsNullOrWhiteSpace(_txtPwd.Text) ||
            string.IsNullOrWhiteSpace(_txtNuePass.Text) || string.IsNullOrWhiteSpace(_txtNuePass2.Text))
        {
            MessageBox.Show("Debe completar todos los campos para cambiar la contraseña.", "Validación", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        if (_txtNuePass.Text != _txtNuePass2.Text)
        {
            MessageBox.Show("La confirmación del password no coincide.", "Validación", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        var ok = _authService.CambiarPassword(_txtUsuario.Text.Trim(), _txtPwd.Text, _txtNuePass.Text);
        if (!ok)
        {
            MessageBox.Show("Debe ingresar el password actual correcto.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        MessageBox.Show("Password actualizado correctamente.", "OK", MessageBoxButtons.OK, MessageBoxIcon.Information);
        _txtPwd.Text = _txtNuePass.Text;
        _txtNuePass.Clear();
        _txtNuePass2.Clear();
        _txtNuePass.Enabled = false;
        _txtNuePass2.Enabled = false;
        _btnGuardar.Enabled = false;
    }
}
