# Región Latina para Windows. Creado por Osvaldo Luis Ortiz Martínez.
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
try { Add-Type -AssemblyName System.Speech } catch {}

$Nombre = 'Región Latina'
$Stream = 'http://jcbroadcast.org:8000/regionlatina'
$Dir = $PSScriptRoot
$Version = '1.0'
try { $Version = (Get-Content (Join-Path $Dir 'version.txt') -Raw).Trim() } catch {}
$TextoBienvenida = 'Bienvenidos a Región Latina, una estación netamente con música variada y entretenimiento, las 24 horas.'

$Reflexiones = @(
    '#FFFFFF',
    'Hoy es un buen día para sonreír.',
    'Cada día trae una nueva oportunidad.',
    'Tú puedes con todo lo que te propongas.',
    'La música alegra el corazón.',
    'Respira hondo y disfruta el momento.',
    'Lo mejor está por venir.',
    'Gracias por acompañarnos, eres parte de nuestra familia.',
    'Con buena música, todo se siente mejor.',
    'Un paso a la vez, así se llega lejos.',
    'Hoy tu esfuerzo vale la pena.',
    'La variación es el sabor, ¡disfruta!',
    'Tu alegría contagia a los demás.',
    'La vida es más bonita cuando se comparte.',
    'Una canción puede cambiarte el día.',
    'Nunca estás solo, la radio te acompaña.',
    'Lo importante es seguir caminando.',
    'Agradece lo que tienes y sonríe por lo que viene.',
    'Cada mañana es una página en blanco.',
    'La paciencia también es una forma de avanzar.',
    'Las pequeñas cosas hacen los grandes días.',
    'Que la música llene tu casa de alegría.',
    'Hoy puedes ser la sonrisa de alguien más.',
    'Después de la tormenta siempre sale el sol.',
    'Un buen amigo y una buena canción lo arreglan todo.',
    'Cree en ti, tienes más fuerza de la que imaginas.',
    'La constancia vence al cansancio.',
    'Disfruta hoy, que mañana será otro regalo.',
    'Tu familia, tu música, tu radio: aquí estamos contigo.',
    'Hablar con cariño abre todas las puertas.',
    'Que no te falte ritmo en el corazón.',
    'Cada canción cuenta una historia, y tú eres parte de la nuestra.',
    'Un día a la vez, con calma y con fe.',
    'Regalar una sonrisa no cuesta nada.',
    'Escuchar es una manera de querer.',
    'Quien da alegría, la recibe de vuelta.',
    'Hoy es un día perfecto para empezar de nuevo.',
    'La buena compañía hace corto el camino.',
    'Baila aunque sea con el alma.',
    'Lo bueno de la vida se disfruta en buena compañía.',
    'Gracias por estar al otro lado de la radio.',
    'rl',
    'mi',
    'mi'
)

# Programación (hora de Ecuador). Días: 0 domingo ... 6 sábado
$Programas = @(
    @{ D = @(2,3);       I = 22; F = 24; N = 'Melodías para el Alma'; S = 'Dynamix FM' },
    @{ D = @(5);         I = 18; F = 19; N = 'Tu Espacio Infantil'; S = 'Dynamix FM' },
    @{ D = @(6);         I = 22; F = 24; N = 'El Parrandero'; S = 'Dynamix FM' },
    @{ D = @(0);         I = 15; F = 16; N = 'Tejano Vive'; S = 'ASHX' },
    @{ D = @(0);         I = 16; F = 18; N = 'La Hora Duranguense'; S = 'ASHX' },
    @{ D = @(1,2,3,4);   I = 20; F = 22; N = 'Recuerdos del Ayer'; S = 'Radio Atómica' },
    @{ D = @(1,2,3,4,5); I = 19; F = 22; N = 'El Mecedor Paisa'; S = 'Radio Atómica' }
)
$NombresDia = @('domingo','lunes','martes','miércoles','jueves','viernes','sábado')

function HoraEcuador {
    try { return [TimeZoneInfo]::ConvertTimeBySystemTimeZoneId([DateTime]::UtcNow, 'SA Pacific Standard Time') }
    catch { return [DateTime]::UtcNow.AddHours(-5) }
}
function FormatoHora($h) {
    $h = $h % 24
    $suf = if ($h -ge 12) { 'pm' } else { 'am' }
    $x = $h % 12; if ($x -eq 0) { $x = 12 }
    return "$x $suf"
}
function ProgramaAhora {
    $t = HoraEcuador
    $d = [int]$t.DayOfWeek; $h = $t.Hour
    foreach ($p in $Programas) {
        if ($p.D -contains $d -and $h -ge $p.I -and $h -lt $p.F) {
            return "Ahora: $($p.N). Retransmisión de $($p.S), hasta las $(FormatoHora $p.F)."
        }
    }
    return 'Ahora: programación musical de Región Latina, en vivo.'
}
function ProgramaSigue {
    $t = HoraEcuador
    for ($k = 0; $k -lt 7; $k++) {
        $f = $t.AddDays($k); $d = [int]$f.DayOfWeek
        $lista = $Programas | Where-Object { $_.D -contains $d } | Sort-Object { $_.I }
        foreach ($p in $lista) {
            if ($k -eq 0 -and $p.I -le $t.Hour) { continue }
            $cuando = if ($k -eq 0) { 'hoy' } elseif ($k -eq 1) { 'mañana' } else { 'el ' + $NombresDia[$d] }
            return "Sigue: $($p.N), $cuando a las $(FormatoHora $p.I)."
        }
    }
    return ''
}

$voz = $null
try { $voz = New-Object System.Speech.Synthesis.SpeechSynthesizer } catch {}
function Decir($t) { if ($voz) { try { $voz.SpeakAsyncCancelAll(); $voz.SpeakAsync($t) | Out-Null } catch {} } }
$script:leerTitulos = $false

$wmp = New-Object -ComObject WMPlayer.OCX
$wmp.settings.volume = 80
$script:sonando = $false

$form = New-Object System.Windows.Forms.Form
$form.Text = "$Nombre - creado por Osvaldo Luis Ortiz Martínez"
$form.Width = 560; $form.Height = 760; $form.StartPosition = 'CenterScreen'
$form.Font = New-Object System.Drawing.Font('Segoe UI', 13)
$form.BackColor = [System.Drawing.ColorTranslator]::FromHtml('#0B1930')
try { $ico = Join-Path $Dir 'region-latina.ico'; if (Test-Path $ico) { $form.Icon = New-Object System.Drawing.Icon($ico) } } catch {}

$estado = New-Object System.Windows.Forms.Label
$estado.Dock = 'Top'; $estado.Height = 64; $estado.TextAlign = 'MiddleCenter'
$estado.AccessibleName = 'Estado'
$estado.ForeColor = [System.Drawing.ColorTranslator]::FromHtml('#FFC72C')
$estado.Font = New-Object System.Drawing.Font('Segoe UI', 13, [System.Drawing.FontStyle]::Bold)
$estado.Text = 'Región Latina. La variación es el sabor.'

$lema = New-Object System.Windows.Forms.Label
$lema.Dock = 'Top'; $lema.Height = 40; $lema.TextAlign = 'MiddleCenter'
$lema.ForeColor = [System.Drawing.ColorTranslator]::FromHtml('#3EE0CF')
$lema.Text = 'La variación es el sabor'
$lema.AccessibleName = 'La variación es el sabor. Región Latina, desde Ecuador para el mundo.'

function EstablecerEstado($t, [bool]$hablar = $true) {
    $estado.Text = $t
    if ($hablar -and $script:leerTitulos) { Decir $t }
}

function Boton($texto, $accion) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $texto; $b.AccessibleName = $texto
    $b.Dock = 'Top'; $b.Height = 46; $b.AutoEllipsis = $true
    $b.FlatStyle = 'System'
    $b.Add_Click($accion)
    return $b
}

$panel = New-Object System.Windows.Forms.Panel
$panel.Dock = 'Fill'; $panel.Padding = '12,6,12,12'; $panel.AutoScroll = $true
$form.Controls.Add($panel)
$form.Controls.Add($lema)
$form.Controls.Add($estado)

$logo = New-Object System.Windows.Forms.PictureBox
$logo.Dock = 'Top'; $logo.Height = 150; $logo.SizeMode = 'Zoom'
$logo.AccessibleName = 'Logo de Región Latina, la variación es el sabor'
try { $lp = Join-Path $Dir 'region-latina-logo.png'; if (Test-Path $lp) { $logo.Image = [System.Drawing.Image]::FromFile($lp) } } catch {}
$form.Controls.Add($logo)

$script:ultimoTitulo = ''
$accPlay = {
    try {
        $wmp.URL = $Stream
        $wmp.controls.play()
        $script:sonando = $true
        EstablecerEstado ('Conectando… ' + (ProgramaAhora))
    } catch { EstablecerEstado 'No se pudo conectar. Revisa tu internet e intenta otra vez.' }
}
$accStop = {
    try { $wmp.controls.pause() } catch {}
    try { $wmp.controls.stop() } catch {}
    $script:sonando = $false
    EstablecerEstado 'Pausada.'
}
$accMas = {
    $wmp.settings.volume = [Math]::Min(100, $wmp.settings.volume + 10)
    EstablecerEstado ("Volumen " + $wmp.settings.volume + " de 100.")
}
$accMenos = {
    $wmp.settings.volume = [Math]::Max(0, $wmp.settings.volume - 10)
    EstablecerEstado ("Volumen " + $wmp.settings.volume + " de 100.")
}
$accProg = {
    $t = (ProgramaAhora) + ' ' + (ProgramaSigue)
    EstablecerEstado $t
}
$accMot = {
    $m = $Reflexiones | Get-Random
    EstablecerEstado $m
}
$accBienv = {
    Reproducir-Bienvenida
}
$accWa1 = { try { Start-Process 'https://wa.me/593999911210'; EstablecerEstado 'Abriendo WhatsApp con Ana Lucía Núñez Iza, subdirectora.' } catch {} }
$accWa2 = { try { Start-Process 'https://wa.me/593963227048'; EstablecerEstado 'Abriendo WhatsApp con Osvaldo Luis Ortiz Martínez, director.' } catch {} }
$accAbout = {
    $lic = ''
    try { $lic = Get-Content (Join-Path $Dir 'LICENCIA.txt') -Raw -Encoding UTF8 } catch {}
    $lf = New-Object System.Windows.Forms.Form
    $lf.Text = "Acerca de $Nombre"; $lf.Width = 720; $lf.Height = 600; $lf.StartPosition = 'CenterScreen'
    $tb = New-Object System.Windows.Forms.TextBox
    $tb.Multiline = $true; $tb.ReadOnly = $true; $tb.ScrollBars = 'Vertical'; $tb.Dock = 'Fill'
    $tb.AccessibleName = 'Acerca de y licencia'
    $tb.Text = "$Nombre para Windows, versión $Version.`r`nCreado por Osvaldo Luis Ortiz Martínez.`r`nLa variación es el sabor. Región Latina, desde Ecuador para el mundo.`r`nComuníquese con Ana Lucía Núñez Iza, subdirectora, y Osvaldo Luis Ortiz Martínez, director.`r`n`r`n$lic"
    $tb.Select(0,0)
    $bc = New-Object System.Windows.Forms.Button; $bc.Text = 'Cerrar'; $bc.DialogResult = 'OK'; $bc.Dock = 'Bottom'; $bc.Height = 40
    $lf.Controls.Add($tb); $lf.Controls.Add($bc); $lf.AcceptButton = $bc; $lf.CancelButton = $bc
    [void]$lf.ShowDialog()
}
$accUpd = {
    EstablecerEstado 'Buscando actualización...'
    & (Join-Path $Dir 'Comprobar-Actualizacion.ps1') -Manual
}

$chk = New-Object System.Windows.Forms.CheckBox
$chk.Text = 'Leer en voz alta los títulos y programas'
$chk.AccessibleName = 'Leer en voz alta los títulos y programas'
$chk.Dock = 'Top'; $chk.Height = 46; $chk.ForeColor = [System.Drawing.Color]::White
$chk.Add_CheckedChanged({ $script:leerTitulos = $chk.Checked; if ($chk.Checked) { Decir 'Lectura en voz alta activada.' } else { if ($voz) { $voz.SpeakAsyncCancelAll() } } })

# Se agregan en orden inverso porque van Dock=Top
$panel.Controls.Add((Boton 'Acerca de y licencia' $accAbout))
$panel.Controls.Add((Boton 'Buscar actualización de la app' $accUpd))
$panel.Controls.Add((Boton 'Escribir por WhatsApp a Osvaldo Luis Ortiz Martínez, director' $accWa2))
$panel.Controls.Add((Boton 'Escribir por WhatsApp a Ana Lucía Núñez Iza, subdirectora' $accWa1))
$panel.Controls.Add($chk)
$panel.Controls.Add((Boton 'Escuchar otra vez la bienvenida' $accBienv))
$panel.Controls.Add((Boton 'Una reflexión para hoy' $accMot))
$panel.Controls.Add((Boton 'Programación: qué suena ahora y qué sigue' $accProg))
$panel.Controls.Add((Boton 'Bajar volumen' $accMenos))
$panel.Controls.Add((Boton 'Subir volumen' $accMas))
$panel.Controls.Add((Boton 'Pausar' $accStop))
$panel.Controls.Add((Boton 'Reproducir' $accPlay))
$form.AcceptButton = $null

# Bienvenida automática con la voz aprobada (grabación incluida en la app)
$script:sp = $null
function Reproducir-Bienvenida {
    try {
        $w = Join-Path $Dir 'bienvenida.wav'
        if (Test-Path $w) {
            if ($script:sp) { try { $script:sp.Stop() } catch {} }
            $script:sp = New-Object System.Media.SoundPlayer($w)
            $script:sp.Play()
        }
    } catch {}
    $estado.Text = $TextoBienvenida
}

# Título que suena ahora (si el flujo lo informa) y comprobación de estado
$timerTitulo = New-Object System.Windows.Forms.Timer
$timerTitulo.Interval = 15000
$timerTitulo.Add_Tick({
    try {
        if ($script:sonando) {
            $t = ''
            try { $t = $wmp.currentMedia.getItemInfo('Title') } catch {}
            if (-not $t) { try { $t = $wmp.currentMedia.name } catch {} }
            if ($t -and $t -ne $script:ultimoTitulo -and $t -notmatch '^http') {
                $script:ultimoTitulo = $t
                EstablecerEstado ("Ahora suena: $t")
            }
        }
    } catch {}
})
$timerTitulo.Start()

# Comprobación automática cada 90 minutos mientras la app está abierta
$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 5400000
$timer.Add_Tick({ & (Join-Path $Dir 'Comprobar-Actualizacion.ps1') })
$timer.Start()

$form.Add_FormClosing({
    try { $wmp.controls.stop() } catch {}
    $timer.Stop(); $timerTitulo.Stop()
})

$primero = New-Object System.Windows.Forms.Timer
$primero.Interval = 6000
$primero.Add_Tick({
    $primero.Stop()
    & (Join-Path $Dir 'Comprobar-Actualizacion.ps1')
})
$form.Add_Shown({
    Reproducir-Bienvenida
    $primero.Start()
})

[void]$form.ShowDialog()
try { [Runtime.InteropServices.Marshal]::ReleaseComObject($wmp) | Out-Null } catch {}
