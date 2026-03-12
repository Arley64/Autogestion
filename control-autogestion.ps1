Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$ProjectPath = Split-Path -Parent $MyInvocation.MyCommand.Path
$global:RunnerProcess = $null

function Update-Status {
    param(
        [string]$Text,
        [System.Drawing.Color]$Color
    )
    $statusLabel.Text = "Estado: $Text"
    $statusLabel.ForeColor = $Color
}

function Is-RunnerAlive {
    if ($null -eq $global:RunnerProcess) { return $false }
    try {
        return -not $global:RunnerProcess.HasExited
    }
    catch {
        return $false
    }
}

function Get-EnvVarFromFile {
    param(
        [string]$EnvPath,
        [string]$Key
    )
    if (-not (Test-Path $EnvPath)) { return "" }
    $linea = Select-String -Path $EnvPath -Pattern ("^\s*" + [Regex]::Escape($Key) + "\s*=") | Select-Object -First 1
    if ($null -eq $linea) { return "" }
    $texto = [string]$linea.Line
    $partes = $texto.Split("=", 2)
    if ($partes.Length -lt 2) { return "" }
    return $partes[1].Trim()
}

$form = New-Object System.Windows.Forms.Form
$form.Text = "Control AUTOGESTION"
$form.Size = New-Object System.Drawing.Size(700, 300)
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false
$form.KeyPreview = $true

$titleLabel = New-Object System.Windows.Forms.Label
$titleLabel.Text = "Ejecutor de AUTOGESTION"
$titleLabel.Font = New-Object System.Drawing.Font("Segoe UI", 14, [System.Drawing.FontStyle]::Bold)
$titleLabel.AutoSize = $true
$titleLabel.Location = New-Object System.Drawing.Point(20, 20)
$form.Controls.Add($titleLabel)

$infoLabel = New-Object System.Windows.Forms.Label
$infoLabel.Text = "Selecciona Excel. Iniciar ejecuta autogestion para todas las placas del archivo."
$infoLabel.AutoSize = $true
$infoLabel.Location = New-Object System.Drawing.Point(22, 62)
$form.Controls.Add($infoLabel)

$excelLabel = New-Object System.Windows.Forms.Label
$excelLabel.Text = "Archivo Excel:"
$excelLabel.AutoSize = $true
$excelLabel.Location = New-Object System.Drawing.Point(22, 98)
$form.Controls.Add($excelLabel)

$excelTextBox = New-Object System.Windows.Forms.TextBox
$excelTextBox.Size = New-Object System.Drawing.Size(500, 30)
$excelTextBox.Location = New-Object System.Drawing.Point(22, 120)
$excelTextBox.Anchor = "Top, Left, Right"
$form.Controls.Add($excelTextBox)

$excelBrowseButton = New-Object System.Windows.Forms.Button
$excelBrowseButton.Text = "Examinar..."
$excelBrowseButton.Size = New-Object System.Drawing.Size(120, 28)
$excelBrowseButton.Location = New-Object System.Drawing.Point(535, 118)
$form.Controls.Add($excelBrowseButton)

$modo100Label = New-Object System.Windows.Forms.Label
$modo100Label.Text = "Clave modo 100%:"
$modo100Label.AutoSize = $true
$modo100Label.Location = New-Object System.Drawing.Point(22, 156)
$modo100Label.Visible = $false
$form.Controls.Add($modo100Label)

$modo100TextBox = New-Object System.Windows.Forms.TextBox
$modo100TextBox.Size = New-Object System.Drawing.Size(220, 30)
$modo100TextBox.Location = New-Object System.Drawing.Point(140, 152)
$modo100TextBox.UseSystemPasswordChar = $true
$modo100TextBox.Visible = $false
$form.Controls.Add($modo100TextBox)

$statusLabel = New-Object System.Windows.Forms.Label
$statusLabel.Text = "Estado: Detenido"
$statusLabel.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
$statusLabel.AutoSize = $true
$statusLabel.Location = New-Object System.Drawing.Point(22, 190)
$statusLabel.ForeColor = [System.Drawing.Color]::Firebrick
$form.Controls.Add($statusLabel)

$startButton = New-Object System.Windows.Forms.Button
$startButton.Text = "Iniciar"
$startButton.Size = New-Object System.Drawing.Size(180, 45)
$startButton.Location = New-Object System.Drawing.Point(22, 220)
$form.Controls.Add($startButton)

$defaultExcelPath = Join-Path $ProjectPath "export.xlsx"
if (Test-Path $defaultExcelPath) {
    $excelTextBox.Text = $defaultExcelPath
}

$excelBrowseButton.Add_Click({
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Title = "Seleccionar archivo Excel"
    $dialog.Filter = "Archivos Excel (*.xlsx;*.xls)|*.xlsx;*.xls|Todos los archivos (*.*)|*.*"
    $dialog.InitialDirectory = $ProjectPath
    if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $excelTextBox.Text = $dialog.FileName
    }
})

$form.Add_KeyDown({
    if ($_.Control -and $_.Alt -and $_.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
        $mostrarClave = -not $modo100Label.Visible
        $modo100Label.Visible = $mostrarClave
        $modo100TextBox.Visible = $mostrarClave
        if ($mostrarClave) {
            $modo100TextBox.Focus()
            Update-Status -Text "Modo 100% habilitado (requiere clave)" -Color ([System.Drawing.Color]::DarkOrange)
        }
        else {
            $modo100TextBox.Text = ""
            Update-Status -Text "Modo Excel activo" -Color ([System.Drawing.Color]::SteelBlue)
        }
        $_.SuppressKeyPress = $true
    }
})

$startButton.Add_Click({
    if (Is-RunnerAlive) {
        Update-Status -Text "Ya hay un proceso ejecutandose" -Color ([System.Drawing.Color]::DarkOrange)
        return
    }

    $comando = ""
    $estadoEjecucion = ""

    if ($modo100Label.Visible) {
        $clave = $modo100TextBox.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($clave)) {
            Update-Status -Text "Ingresa la clave del modo 100%" -Color ([System.Drawing.Color]::Firebrick)
            return
        }
        $envPath = Join-Path $ProjectPath ".env"
        $hashModo100 = Get-EnvVarFromFile -EnvPath $envPath -Key "PASSWORD_MODO_100_HASH"
        if ([string]::IsNullOrWhiteSpace($hashModo100)) {
            Update-Status -Text "Falta PASSWORD_MODO_100_HASH en .env" -Color ([System.Drawing.Color]::Firebrick)
            return
        }
        $comando = "npm start -- --password-modo100 `"$clave`""
        $estadoEjecucion = "Ejecutando modo 100%..."
    }
    else {
        $excelPath = $excelTextBox.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($excelPath)) {
            Update-Status -Text "Debes anexar un Excel" -Color ([System.Drawing.Color]::Firebrick)
            return
        }
        if (-not (Test-Path $excelPath)) {
            Update-Status -Text "El archivo Excel no existe" -Color ([System.Drawing.Color]::Firebrick)
            return
        }
        $comando = "npm start -- --excel `"$excelPath`""
        $estadoEjecucion = "Ejecutando autogestion desde Excel..."
    }

    try {
        $global:RunnerProcess = Start-Process `
            -FilePath "cmd.exe" `
            -ArgumentList "/c", $comando `
            -WorkingDirectory $ProjectPath `
            -PassThru `
            -WindowStyle Normal

        $startButton.Enabled = $false
        $excelBrowseButton.Enabled = $false
        $excelTextBox.Enabled = $false
        $modo100TextBox.Enabled = $false
        Update-Status -Text $estadoEjecucion -Color ([System.Drawing.Color]::ForestGreen)
    }
    catch {
        Update-Status -Text ("Error al iniciar: " + $_.Exception.Message) -Color ([System.Drawing.Color]::Firebrick)
    }
})

$pollTimer = New-Object System.Windows.Forms.Timer
$pollTimer.Interval = 1200
$pollTimer.Add_Tick({
    if (-not (Is-RunnerAlive) -and -not $startButton.Enabled) {
        $startButton.Enabled = $true
        $excelBrowseButton.Enabled = $true
        $excelTextBox.Enabled = $true
        $modo100TextBox.Enabled = $true
        Update-Status -Text "Finalizado" -Color ([System.Drawing.Color]::SteelBlue)
    }
})
$pollTimer.Start()

$form.Add_FormClosing({
    if (Is-RunnerAlive) {
        $respuesta = [System.Windows.Forms.MessageBox]::Show(
            "Hay un proceso en ejecucion. ¿Deseas detenerlo antes de cerrar?",
            "Confirmar cierre",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Question
        )
        if ($respuesta -eq [System.Windows.Forms.DialogResult]::Yes) {
            try {
                & taskkill /PID $global:RunnerProcess.Id /T /F | Out-Null
            }
            catch {
            }
        }
    }
})

[void]$form.ShowDialog()
