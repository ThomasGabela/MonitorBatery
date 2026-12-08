#requires -Version 5.1
<#
.SYNOPSIS
    Resume todas las sesiones del Monitor de batería y energía en un informe HTML.
.DESCRIPTION
    informes\informe.html: una tarjeta por sesión (cuánto grabó, si se cerró bien, la batería, los
    juegos y lo raro que encontró), con filtros que se eligen con un clic. Funciona sin internet:
    es solo HTML y CSS.
    informes\sesiones\: el detalle completo de cada sesión, en su propia página.
    Cada sesión terminada se analiza una sola vez y se guarda; las siguientes veces solo se analizan
    las nuevas y la que está en curso. Solo lee los registros: no necesita permisos de
    administrador ni cambia nada del equipo.
.EXAMPLE
    .\analizar.ps1                  # informe de todas las sesiones, y lo abre en el navegador
.EXAMPLE
    .\analizar.ps1 -Rehacer         # vuelve a analizar todas, sin usar lo guardado
#>
param(
    [switch]$NoAbrir,      # no abre el navegador ni espera una tecla si hay un error (pruebas)
    [switch]$Rehacer,
    [string]$Registros = (Join-Path $env:USERPROFILE 'MonitorBateria\registros')
)

$ErrorActionPreference = 'Stop'
try { $Host.UI.RawUI.WindowTitle = 'Informe del monitor de batería' } catch { }
# Súbelo al cambiar el análisis: así se rehacen las sesiones guardadas
$VersionAnalisis = 8
$inv = [Globalization.CultureInfo]::InvariantCulture
$es = New-Object Globalization.CultureInfo 'es-ES'
$estilo = [Globalization.NumberStyles]::Float
$fmtHora = 'yyyy-MM-dd HH:mm:ss.fff'
$NaN = [double]::NaN
$cronometro = [Diagnostics.Stopwatch]::StartNew()

# Programas que suelen llegar empaquetados con otros instaladores
$patronNoDeseados = '(?i)coccoc|utweb|utorrent|browser_assistant|opera_autoupdate|onelaunch|wavebrowser|webcompanion|pcappstore'

# Códigos de salida que indican que el programa falló (no un cierre normal)
$codigosFallo = @{
    '0xC0000005' = 'acceso a memoria no válido'; '0xC0000409' = 'desbordamiento de búfer'; '0xC0000374' = 'memoria dañada'
    '0xC00000FD' = 'desbordamiento de pila'; '0xC0000142' = 'no pudo iniciarse'; '0xC000001D' = 'instrucción no válida'
    '0xC0000017' = 'sin memoria'; '0xE0434352' = 'error de .NET'; '0xC06D007E' = 'falta un módulo'
}

# ------------------------------------------------------------------ utilidades

# Separa una línea CSV respetando las comillas
function Dividir([string]$linea) {
    if ($linea.IndexOf('"') -lt 0) { return ,$linea.Split(',') }
    $campos = New-Object System.Collections.Generic.List[string]
    $sb = New-Object System.Text.StringBuilder
    $entre = $false
    for ($i = 0; $i -lt $linea.Length; $i++) {
        $ch = $linea[$i]
        if ($entre) {
            if ($ch -eq '"') {
                if ($i + 1 -lt $linea.Length -and $linea[$i + 1] -eq '"') { [void]$sb.Append('"'); $i++ } else { $entre = $false }
            }
            else { [void]$sb.Append($ch) }
        }
        elseif ($ch -eq '"') { $entre = $true }
        elseif ($ch -eq ',') { $campos.Add($sb.ToString()); [void]$sb.Clear() }
        else { [void]$sb.Append($ch) }
    }
    $campos.Add($sb.ToString())
    return ,$campos.ToArray()
}

# Abre un CSV del monitor aunque el monitor lo esté escribiendo en ese momento
function Abrir-Csv([string]$ruta) {
    if (-not (Test-Path -LiteralPath $ruta)) { return $null }
    $fs = New-Object IO.FileStream($ruta, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
    $lector = New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8)
    $cabecera = $lector.ReadLine()
    if ($cabecera -eq $null) { $lector.Dispose(); return $null }
    $col = @{}
    $nombres = Dividir $cabecera
    for ($i = 0; $i -lt $nombres.Length; $i++) { $col[$nombres[$i].Trim([char]0xFEFF)] = $i }
    return [pscustomobject]@{ Lector = $lector; Col = $col; Columnas = $nombres.Length }
}

# CSV pequeño entero en memoria
function Leer-Tabla([string]$ruta) {
    $tabla = [pscustomobject]@{ Col = @{}; Filas = New-Object 'System.Collections.Generic.List[string[]]' }
    $csv = Abrir-Csv $ruta
    if ($csv -eq $null) { return $tabla }
    $tabla.Col = $csv.Col
    try {
        while (($linea = $csv.Lector.ReadLine()) -ne $null) {
            if ($linea.Length -eq 0) { continue }
            $campos = Dividir $linea
            if ($campos.Length -ge $csv.Columnas) { $tabla.Filas.Add($campos) }
        }
    }
    finally { $csv.Lector.Dispose() }
    return $tabla
}

function Num([string]$s) { $v = 0.0; if ([double]::TryParse($s, $estilo, $inv, [ref]$v)) { return $v } return $NaN }
function Hx($texto) { return [Net.WebUtility]::HtmlEncode([string]$texto) }
function Fmt([double]$v, [int]$dec = 0, [string]$unidad = '') {
    if ([double]::IsNaN($v) -or [double]::IsInfinity($v)) { return 'n/d' }
    return $v.ToString("N$dec", $es) + $unidad
}
# Máximos que empiezan en 0: si siguen en 0 es que no hubo datos (p. ej. temperatura de una GPU que no es NVIDIA)
function Pos([double]$v) { if ($v -gt 0) { return $v } return $NaN }
function Dur([double]$seg) {
    if ([double]::IsNaN($seg)) { return 'n/d' }
    $t = [TimeSpan]::FromSeconds([math]::Round([math]::Max(0, $seg)))
    if ($t.TotalHours -ge 1) { return '{0} h {1:00} min' -f [int][math]::Floor($t.TotalHours), $t.Minutes }
    if ($t.TotalMinutes -ge 1) { return '{0} min {1:00} s' -f $t.Minutes, $t.Seconds }
    return '{0} s' -f $t.Seconds
}
function Corta([datetime]$t) { return $t.ToString('dd/MM HH:mm:ss', $inv) }

# Tabla HTML a partir de objetos; las columnas en $numericas se alinean a la derecha
function Html-Tabla($filas, [string[]]$columnas, [string[]]$numericas = @()) {
    $lista = @($filas)
    if ($lista.Count -eq 0) { return '<p class="tenue">Sin datos.</p>' }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<div class="desliza"><table><thead><tr>')
    foreach ($c in $columnas) { [void]$sb.Append('<th>' + (Hx $c) + '</th>') }
    [void]$sb.Append('</tr></thead><tbody>')
    foreach ($f in $lista) {
        [void]$sb.Append('<tr>')
        foreach ($c in $columnas) {
            $clase = ''
            if ($numericas -contains $c) { $clase = ' class="n"' }
            # El veredicto de cada programa, en color
            if ($c -eq '¿Fiable?') {
                switch -Wildcard ([string]$f.$c) { 'SOSPECHOSO' { $clase = ' class="v-grave"' } 'Revisar' { $clase = ' class="v-atencion"' } 'No deseado' { $clase = ' class="v-atencion"' } 'Fiable' { $clase = ' class="v-ok"' } }
            }
            [void]$sb.Append("<td$clase>" + (Hx $f.$c) + '</td>')
        }
        [void]$sb.Append('</tr>')
    }
    [void]$sb.Append('</tbody></table></div>')
    return $sb.ToString()
}

# Firma digital de un ejecutable (se recuerda para no comprobar dos veces el mismo). Estado: Valid,
# NotSigned, HashMismatch (el archivo cambió después de firmarlo), NoExiste, SinAcceso, etc.
$firmas = @{}
function Firma-Info([string]$ruta) {
    if ($firmas.ContainsKey($ruta)) { return $firmas[$ruta] }
    $res = [pscustomobject]@{ Estado = 'Desconocido'; Firmante = ''; Texto = 'no se pudo comprobar' }
    if (-not (Test-Path -LiteralPath $ruta)) { $res.Estado = 'NoExiste'; $res.Texto = 'el archivo ya no existe' }
    else {
        try {
            $s = Get-AuthenticodeSignature -LiteralPath $ruta -ErrorAction Stop
            $res.Estado = [string]$s.Status
            if ($s.SignerCertificate) { $res.Firmante = (($s.SignerCertificate.Subject -split ', ')[0]) -replace '^CN=', '' -replace '"', '' }
            switch ($res.Estado) {
                'Valid' { $res.Texto = 'válida: ' + $res.Firmante }
                'NotSigned' { $res.Texto = 'SIN FIRMA' }
                'HashMismatch' { $res.Texto = 'FIRMA ROTA: el archivo cambió después de firmarlo' }
                default { $res.Texto = 'NO VÁLIDA (' + $res.Estado + ')' }
            }
        }
        catch {
            # Las carpetas de los juegos de Xbox y de la Store no dejan leer sus archivos
            if ($_.Exception -is [UnauthorizedAccessException] -or [string]$_.FullyQualifiedErrorId -like '*UnauthorizedAccess*') {
                $res.Estado = 'SinAcceso'; $res.Texto = 'no se puede leer: carpeta protegida'
            }
        }
    }
    $firmas[$ruta] = $res
    return $res
}
function Firma([string]$ruta) { return (Firma-Info $ruta).Texto }

# ------------------------------------------------------------------ ¿es de fiar cada programa?

# Qué es cada proceso habitual, en palabras sencillas. Si no está aquí, se usa la descripción que trae el
# propio archivo (que suele estar en inglés).
$explicaciones = @{
    'system' = 'Núcleo de Windows'; 'idle' = 'Tiempo libre del procesador (no es un programa)'; 'registry' = 'Registro de Windows cargado en memoria'
    'memory compression' = 'Compresión de memoria de Windows'; 'secure system' = 'Seguridad del núcleo de Windows (aislamiento)'
    'smss.exe' = 'Arranque de la sesión de Windows'; 'csrss.exe' = 'Subsistema de Windows (ventanas y consola); imprescindible'
    'wininit.exe' = 'Inicio de Windows'; 'winlogon.exe' = 'Inicio de sesión de Windows'; 'services.exe' = 'Administrador de servicios de Windows'
    'lsass.exe' = 'Seguridad de Windows: contraseñas e inicio de sesión'; 'lsaiso.exe' = 'Protección de credenciales de Windows'
    'svchost.exe' = 'Contenedor de servicios de Windows (es normal que haya muchos a la vez)'
    'explorer.exe' = 'Explorador de Windows: escritorio, barra de tareas y carpetas'; 'dwm.exe' = 'Dibuja las ventanas y efectos de Windows (Administrador de ventanas del escritorio)'
    'audiodg.exe' = 'Motor de audio de Windows: procesa el sonido y sus efectos, aislado del resto por seguridad'
    'conhost.exe' = 'Ventana de consola de Windows (acompaña a los programas de línea de comandos)'; 'taskhostw.exe' = 'Ejecuta tareas programadas de Windows'
    'runtimebroker.exe' = 'Controla los permisos de las apps de la Microsoft Store'; 'sihost.exe' = 'Shell de Windows (menú Inicio, notificaciones)'
    'fontdrvhost.exe' = 'Controlador de fuentes de Windows'; 'ctfmon.exe' = 'Teclado, idiomas y escritura de Windows'
    'dllhost.exe' = 'Componentes de Windows (miniaturas, vistas previas...)'; 'rundll32.exe' = 'Ejecuta funciones de Windows por encargo de otros programas'
    'spoolsv.exe' = 'Cola de impresión de Windows'; 'searchindexer.exe' = 'Indexador de búsqueda de Windows'; 'searchhost.exe' = 'Búsqueda de la barra de tareas de Windows'
    'searchapp.exe' = 'Búsqueda de la barra de tareas de Windows'; 'searchprotocolhost.exe' = 'Indexador de búsqueda de Windows'; 'searchfilterhost.exe' = 'Indexador de búsqueda de Windows'
    'startmenuexperiencehost.exe' = 'Menú Inicio de Windows'; 'shellexperiencehost.exe' = 'Paneles de Windows (reloj, centro de actividades)'
    'shellhost.exe' = 'Paneles de Windows (configuración rápida)'; 'textinputhost.exe' = 'Teclado táctil, emojis y escritura de Windows'
    'applicationframehost.exe' = 'Marco de ventana de las apps de la Microsoft Store'; 'wmiprvse.exe' = 'Información del sistema para otros programas (WMI)'
    'msmpeng.exe' = 'Antivirus Microsoft Defender: analiza los archivos en tiempo real'; 'nissrv.exe' = 'Microsoft Defender: protección de red'
    'mpdefendercoreservice.exe' = 'Microsoft Defender: servicio principal'; 'mpcmdrun.exe' = 'Microsoft Defender: análisis y actualizaciones'
    'securityhealthservice.exe' = 'Seguridad de Windows: estado de la protección'; 'securityhealthsystray.exe' = 'Icono de Seguridad de Windows'
    'smartscreen.exe' = 'Windows SmartScreen: avisa de programas y webs peligrosas'; 'msiexec.exe' = 'Instalador de Windows (instala o desinstala programas)'
    'werfault.exe' = 'Informe de errores de Windows (aparece cuando algo falla)'; 'wermgr.exe' = 'Informe de errores de Windows'
    'backgroundtaskhost.exe' = 'Tareas en segundo plano de las apps de la Store'; 'taskmgr.exe' = 'Administrador de tareas'
    'cmd.exe' = 'Símbolo del sistema (consola de comandos)'; 'powershell.exe' = 'PowerShell (consola de comandos y scripts)'; 'pwsh.exe' = 'PowerShell 7 (consola de comandos y scripts)'
    'mshta.exe' = 'Ejecuta aplicaciones HTML de Windows (casi nadie lo usa; algunos virus sí)'; 'wscript.exe' = 'Ejecuta scripts de Windows (.vbs, .js)'
    'cscript.exe' = 'Ejecuta scripts de Windows (.vbs, .js)'; 'regsvr32.exe' = 'Registra componentes de Windows'
    'tiworker.exe' = 'Windows Update: instala actualizaciones'; 'trustedinstaller.exe' = 'Windows Update: instalador de módulos'
    'usocoreworker.exe' = 'Windows Update: busca actualizaciones'; 'mousocoreworker.exe' = 'Windows Update: busca actualizaciones'
    'compattelrunner.exe' = 'Diagnóstico y compatibilidad de Windows'; 'sppsvc.exe' = 'Activación de la licencia de Windows'
    'wudfhost.exe' = 'Controladores de dispositivos de Windows'; 'dashost.exe' = 'Emparejamiento de dispositivos (Bluetooth, etc.)'
    'lockapp.exe' = 'Pantalla de bloqueo de Windows'; 'widgets.exe' = 'Widgets de Windows'; 'widgetservice.exe' = 'Widgets de Windows'
    'phoneexperiencehost.exe' = 'Vincular al teléfono (Phone Link)'; 'gamebar.exe' = 'Barra de juego de Xbox (Win + G)'; 'gamebarftserver.exe' = 'Barra de juego de Xbox'
    'gamingservices.exe' = 'Servicios de juegos de Xbox y la Store'; 'gameinputsvc.exe' = 'Mandos y teclados para juegos (GameInput de Microsoft)'
    'msedge.exe' = 'Navegador Microsoft Edge'; 'msedgewebview2.exe' = 'Componente de Edge que usan otras apps para mostrar contenido web'
    'onedrive.exe' = 'OneDrive: sincroniza tus archivos con la nube de Microsoft'; 'ms-teams.exe' = 'Microsoft Teams'; 'teams.exe' = 'Microsoft Teams'
    'chrome.exe' = 'Navegador Google Chrome'; 'firefox.exe' = 'Navegador Mozilla Firefox'; 'opera.exe' = 'Navegador Opera'; 'brave.exe' = 'Navegador Brave'
    'discord.exe' = 'Discord: chat de voz y texto'; 'spotify.exe' = 'Spotify: música'; 'whatsapp.exe' = 'WhatsApp'; 'zoom.exe' = 'Zoom: videollamadas'
    'steam.exe' = 'Steam: tienda y lanzador de juegos de Valve'; 'steamwebhelper.exe' = 'Steam: muestra la tienda y la biblioteca (navegador interno)'
    'steamservice.exe' = 'Steam: servicio de instalación'; 'gameoverlayui.exe' = 'Superposición de Steam dentro de los juegos'
    'epicgameslauncher.exe' = 'Lanzador de Epic Games'; 'epicwebhelper.exe' = 'Lanzador de Epic Games (navegador interno)'
    'wallpaper64.exe' = 'Wallpaper Engine: fondos de pantalla animados'; 'wallpaper32.exe' = 'Wallpaper Engine: fondos de pantalla animados'
    'webwallpaper32.exe' = 'Wallpaper Engine: fondos animados hechos con páginas web'
    'nvcontainer.exe' = 'Servicios de NVIDIA (controlador y NVIDIA App)'; 'nvidia overlay.exe' = 'Superposición de NVIDIA (capturas, grabación, rendimiento)'
    'nvidia app.exe' = 'NVIDIA App: controladores y ajustes de la tarjeta gráfica'; 'nvdisplay.container.exe' = 'Servicios del controlador de NVIDIA'
    'nvidia-smi.exe' = 'Herramienta de NVIDIA que usa el monitor para leer la tarjeta gráfica'; 'nvsphelper64.exe' = 'Grabación de NVIDIA (ShadowPlay)'
    'razer synapse 3.exe' = 'Razer Synapse: configuración de ratones y teclados Razer'; 'lghub.exe' = 'Logitech G HUB: configuración de periféricos Logitech'
    'icue.exe' = 'Corsair iCUE: configuración de periféricos Corsair'; 'msi.centralserver.exe' = 'MSI Center: ajustes del portátil MSI'
    'msiafterburner.exe' = 'MSI Afterburner: ajustes y monitor de la tarjeta gráfica'; 'rtss.exe' = 'RivaTuner: contador de FPS en pantalla'
    'obs64.exe' = 'OBS Studio: grabación y streaming'; 'vgc.exe' = 'Riot Vanguard: antitrampas de Valorant y League of Legends'
    'vgtray.exe' = 'Riot Vanguard: icono del antitrampas'; 'easyanticheat.exe' = 'Easy Anti-Cheat: antitrampas de varios juegos'
    'rtkauduservice64.exe' = 'Servicio de audio Realtek'; 'igfxem.exe' = 'Gráficos Intel'; 'java.exe' = 'Java (lo usan Minecraft y otros programas)'
    'javaw.exe' = 'Java (lo usan Minecraft y otros programas)'; 'python.exe' = 'Python (lenguaje de programación)'; 'node.exe' = 'Node.js (lenguaje de programación)'
    'code.exe' = 'Visual Studio Code: editor de código'; 'claude.exe' = 'Aplicación de Claude (Anthropic)'
    'holdemmanager.server.exe' = 'Holdem Manager: análisis de partidas de póker'; 'postgres.exe' = 'Base de datos PostgreSQL (la usan Holdem Manager y otros programas)'
    'monitorbateria.exe' = 'Este monitor de batería'
}

# Procesos de Windows que los virus imitan: el de verdad siempre lleva la firma de Microsoft
$procesosWindows = @('svchost.exe', 'csrss.exe', 'lsass.exe', 'services.exe', 'winlogon.exe', 'wininit.exe', 'smss.exe', 'explorer.exe', 'dwm.exe',
    'audiodg.exe', 'conhost.exe', 'taskhostw.exe', 'runtimebroker.exe', 'spoolsv.exe', 'sihost.exe', 'ctfmon.exe', 'dllhost.exe', 'rundll32.exe',
    'searchindexer.exe', 'msmpeng.exe', 'lsaiso.exe', 'fontdrvhost.exe', 'wmiprvse.exe', 'taskmgr.exe', 'regsvr32.exe', 'mshta.exe', 'wscript.exe',
    'cscript.exe', 'msiexec.exe', 'werfault.exe', 'smartscreen.exe', 'securityhealthservice.exe', 'backgroundtaskhost.exe')

# Procesos de Windows que sin permisos de administrador no dejan leer su ubicación: es normal
$protegidosWindows = $procesosWindows + @('system', 'registry', 'memory compression', 'secure system', 'idle', 'nissrv.exe', 'mpdefendercoreservice.exe',
    'sgrmbroker.exe', 'wudfhost.exe', 'dashost.exe', 'sppsvc.exe', 'searchprotocolhost.exe', 'searchfilterhost.exe', 'tiworker.exe', 'trustedinstaller.exe',
    'usocoreworker.exe', 'mousocoreworker.exe', 'compattelrunner.exe', 'securityhealthsystray.exe', 'wermgr.exe')
$sinQue = 'el archivo no lo indica'
$sinMarca = 'sin marca'

# "svchost.exe (Contenedor de servicios...; marca: Microsoft Corporation)", sin lo que no se sabe
function Describir-Programa($e) {
    $extra = @()
    if ($e.Que -and $e.Que -ne $sinQue -and $e.Que -ne 'desconocido') { $extra += $e.Que }
    if ($e.Marca -and $e.Marca -ne $sinMarca -and $e.Marca -ne 'desconocida') { $extra += 'marca: ' + $e.Marca }
    if ($extra.Count -gt 0) { return $e.Nombre + ' (' + ($extra -join '; ') + ')' }
    return $e.Nombre + ' (sin descripción ni marca)'
}

# Cuántas letras hay que cambiar, quitar, poner o intercambiar para pasar de un nombre a otro
# (para detectar imitaciones como svch0st.exe o scvhost.exe)
function Distancia([string]$a, [string]$b) {
    $m = $b.Length + 1   # tabla de (a+1) x (b+1) guardada en una sola fila
    $d = New-Object 'int[]' (($a.Length + 1) * $m)
    for ($i = 0; $i -le $a.Length; $i++) { $d[$i * $m] = $i }
    for ($j = 0; $j -le $b.Length; $j++) { $d[$j] = $j }
    for ($i = 1; $i -le $a.Length; $i++) {
        for ($j = 1; $j -le $b.Length; $j++) {
            $coste = 1
            if ($a[$i - 1] -ceq $b[$j - 1]) { $coste = 0 }
            $arriba = $d[($i - 1) * $m + $j] + 1
            $izquierda = $d[$i * $m + $j - 1] + 1
            $diagonal = $d[($i - 1) * $m + $j - 1] + $coste
            $v = [math]::Min([math]::Min($arriba, $izquierda), $diagonal)
            # Dos letras seguidas intercambiadas cuentan como un solo cambio
            if ($i -gt 1 -and $j -gt 1 -and $a[$i - 1] -ceq $b[$j - 2] -and $a[$i - 2] -ceq $b[$j - 1]) { $v = [math]::Min($v, $d[($i - 2) * $m + $j - 2] + 1) }
            $d[$i * $m + $j] = $v
        }
    }
    return $d[$a.Length * $m + $b.Length]
}

# Qué es un programa, de qué marca, su firma digital y si es de fiar. Nivel: ok, info, atencion o grave.
$evaluaciones = @{}
function Evaluar([string]$nombre, [string]$ruta) {
    $clave = $nombre + '|' + $ruta
    if ($evaluaciones.ContainsKey($clave)) { return $evaluaciones[$clave] }
    $n = $nombre.ToLowerInvariant()
    $ev = [pscustomobject]@{ Nombre = $nombre; Ruta = $ruta; Que = [string]$explicaciones[$n]; Marca = ''; Firma = ''; Nivel = 'info'; Veredicto = ''; Motivo = '' }
    $esNombreWin = $procesosWindows -contains $n
    if (-not $ruta) {
        $ev.Firma = 'sin comprobar: no consta su ubicación'
        if ($protegidosWindows -contains $n) {
            $ev.Marca = 'Microsoft (parte de Windows)'; $ev.Veredicto = 'Probablemente fiable'
            $ev.Motivo = 'proceso protegido de Windows: sin permisos de administrador Windows no deja leer su ubicación, y es normal'
        }
        else {
            $ev.Marca = 'desconocida'; $ev.Veredicto = 'No se pudo comprobar'
            $ev.Motivo = 'no consta su ubicación (proceso protegido o sesión de una versión anterior del monitor); con el monitor como administrador se obtienen casi todas'
        }
        if ($ev.Que -eq '') { $ev.Que = 'desconocido' }
        $evaluaciones[$clave] = $ev
        return $ev
    }
    $fi = Firma-Info $ruta
    $ev.Firma = $fi.Texto
    if ($fi.Estado -ne 'NoExiste' -and $fi.Estado -ne 'SinAcceso') {
        try {
            $v = [Diagnostics.FileVersionInfo]::GetVersionInfo($ruta)
            if ($ev.Que -eq '') { $ev.Que = ([string]$v.FileDescription).Trim() }
            if ($ev.Que -eq '') { $ev.Que = ([string]$v.ProductName).Trim() }
            $ev.Marca = ([string]$v.CompanyName).Trim()
            # Sin empresa en el archivo: quien lo firmó y, si no, su línea de copyright
            if ($ev.Marca -eq '' -and $fi.Firmante) { $ev.Marca = $fi.Firmante }
            if ($ev.Marca -eq '') { $ev.Marca = ([string]$v.LegalCopyright).Trim() }
        }
        catch { }
    }
    if ($ev.Marca -eq '' -and $fi.Firmante) { $ev.Marca = $fi.Firmante }
    $id = Identificar $ruta
    $tipo = ''
    if ($id -ne $null) { $tipo = $id.Tipo }
    $deMicrosoft = $fi.Estado -eq 'Valid' -and $fi.Firmante -match '^Microsoft'
    # Sitios donde no suele haber programas: temporales, descargas, la carpeta pública, la papelera, o sueltos
    # en la raíz de un disco, de AppData\Roaming o de ProgramData
    $rutaRara = $ruta -match '(?i)\\AppData\\Local\\Temp\\|\\Downloads\\|\\Descargas\\|\\Users\\Public\\|\\\$Recycle\.Bin\\|^[a-z]:\\[^\\]+\.exe$|\\AppData\\Roaming\\[^\\]+\.exe$|\\ProgramData\\[^\\]+\.exe$'
    $parecido = ''
    if (-not $esNombreWin -and $n.Length -ge 9) {
        foreach ($w in $procesosWindows) {
            if ($w.Length -ge 9 -and [math]::Abs($w.Length - $n.Length) -le 1 -and (Distancia $n $w) -eq 1) { $parecido = $w; break }
        }
    }

    if ($fi.Estado -eq 'HashMismatch') {
        $ev.Nivel = 'grave'; $ev.Veredicto = 'SOSPECHOSO'; $ev.Motivo = 'la firma digital está rota: el archivo se modificó después de firmarlo'
    }
    elseif ($esNombreWin -and -not $deMicrosoft -and $fi.Estado -ne 'NoExiste' -and $fi.Estado -ne 'SinAcceso') {
        $ev.Nivel = 'grave'; $ev.Veredicto = 'SOSPECHOSO'; $ev.Motivo = 'se llama como un proceso de Windows pero no lleva la firma de Microsoft: así se camuflan los virus'
        $ev.Que = 'se hace pasar por: ' + $explicaciones[$n]
    }
    elseif ($parecido -and -not $deMicrosoft) {
        $ev.Nivel = 'grave'; $ev.Veredicto = 'SOSPECHOSO'; $ev.Motivo = 'su nombre es casi igual al de ' + $parecido + ' de Windows: un truco típico de los virus'
    }
    elseif ($fi.Estado -eq 'Valid') {
        $ev.Nivel = 'ok'; $ev.Veredicto = 'Fiable'; $ev.Motivo = 'firma digital válida de ' + $fi.Firmante
        if ($rutaRara) { $ev.Nivel = 'info'; $ev.Veredicto = 'Probablemente fiable'; $ev.Motivo += '; se ejecutó desde una carpeta temporal o de descargas (habitual en instaladores)' }
    }
    elseif ($fi.Estado -eq 'NoExiste') { $ev.Veredicto = 'No se pudo comprobar'; $ev.Motivo = 'el archivo ya no existe (se borró o se desinstaló)' }
    elseif ($fi.Estado -eq 'SinAcceso') {
        if ($ruta -match '(?i)\\WindowsApps\\|\\XboxGames\\|^[a-z]:\\Xbox\\') { $ev.Veredicto = 'Probablemente fiable'; $ev.Motivo = 'app o juego de la Microsoft Store o de Xbox: su carpeta está protegida y no se puede leer' }
        else { $ev.Veredicto = 'No se pudo comprobar'; $ev.Motivo = 'su carpeta está protegida y no se puede leer' }
    }
    elseif ($rutaRara) {
        $ev.Nivel = 'grave'; $ev.Veredicto = 'SOSPECHOSO'; $ev.Motivo = 'no tiene firma digital válida y se ejecutó desde una carpeta temporal, de descargas o pública'
    }
    elseif ($n -eq 'monitorbateria.exe' -and (Test-Path -LiteralPath (Join-Path ([IO.Path]::GetDirectoryName($ruta)) 'analizar.ps1'))) {
        $ev.Veredicto = 'Probablemente fiable'; $ev.Motivo = 'es este monitor de batería: no lleva firma digital porque es un programa casero'
    }
    elseif ($tipo -eq 'instalado' -or $tipo -eq 'store') {
        $ev.Veredicto = 'Probablemente fiable'; $ev.Motivo = 'no tiene firma digital, pero pertenece a «' + $id.Programa + '» (habitual en juegos y programas pequeños)'
    }
    elseif ($tipo -eq 'windows' -or $tipo -eq 'controlador') {
        $ev.Nivel = 'atencion'; $ev.Veredicto = 'Revisar'; $ev.Motivo = 'está en la carpeta de Windows o de un controlador, pero sin firma digital válida'
    }
    else { $ev.Nivel = 'atencion'; $ev.Veredicto = 'Revisar'; $ev.Motivo = 'no tiene firma digital válida ni un programa instalado detrás' }
    if ($ev.Nivel -ne 'grave' -and ($nombre -match $patronNoDeseados -or $ruta -match $patronNoDeseados)) {
        $ev.Nivel = 'atencion'; $ev.Veredicto = 'No deseado'; $ev.Motivo = 'suele llegar escondido en el instalador de otro programa (programa no deseado)'
    }
    if ($ev.Que -eq '') { $ev.Que = $sinQue }
    if ($ev.Marca -eq '') { $ev.Marca = $sinMarca }
    $evaluaciones[$clave] = $ev
    return $ev
}

# ------------------------------------------------------------------ programas instalados

# Carpeta en minúsculas y sin barra final; null si es demasiado corta para identificar nada
function Normalizar([string]$d) {
    if (-not $d) { return $null }
    $d = $d.Trim().Trim('"').TrimEnd('\').ToLowerInvariant()
    if ($d.Length -lt 4) { return $null }
    return $d
}

# Carpeta del ejecutable que aparece en DisplayIcon o UninstallString ("C:\x\y.exe",0 o C:\x\y.exe /args)
function Carpeta-De([string]$s) {
    if (-not $s) { return $null }
    $s = $s.Trim()
    if ($s.StartsWith('"')) { $fin = $s.IndexOf('"', 1); if ($fin -gt 0) { $s = $s.Substring(1, $fin - 1) } }
    else { $i = $s.ToLowerInvariant().IndexOf('.exe'); if ($i -gt 0) { $s = $s.Substring(0, $i + 4) } }
    $s = $s -replace ',\s*-?\d+$', ''
    if ($s -notmatch '^[a-zA-Z]:\\' -or $s -match '(?i)\\(msiexec|rundll32)\.exe$') { return $null }
    try { return Normalizar ([IO.Path]::GetDirectoryName($s)) } catch { return $null }
}

$perfil = Normalizar $env:USERPROFILE
$raices = @(
    @{ Clave = 'pf'; Ruta = 'c:\program files\common files\' }, @{ Clave = 'pf'; Ruta = 'c:\program files (x86)\common files\' },
    @{ Clave = 'pf'; Ruta = 'c:\program files\' }, @{ Clave = 'pf'; Ruta = 'c:\program files (x86)\' },
    @{ Clave = 'lp'; Ruta = $perfil + '\appdata\local\programs\' }, @{ Clave = 'l'; Ruta = $perfil + '\appdata\local\' },
    @{ Clave = 'r'; Ruta = $perfil + '\appdata\roaming\' }, @{ Clave = 'pd'; Ruta = 'c:\programdata\' }
)
# Carpetas demasiado generales: que un programa las declare no dice nada de lo que hay dentro
$genericas = @('c:\program files', 'c:\program files (x86)', 'c:\program files\common files', 'c:\program files (x86)\common files',
    'c:\programdata', 'c:\windows', 'c:\windows\system32', 'c:\windows\syswow64', $perfil, ($perfil + '\appdata\local'),
    ($perfil + '\appdata\roaming'), ($perfil + '\appdata\local\programs'))

# "Fabricante" de una carpeta: la primera carpeta bajo Archivos de programa, AppData, etc. (p. ej. pf:coccoc)
function Clave-Fabricante([string]$dir) {
    if (-not $dir) { return $null }
    foreach ($r in $raices) {
        if ($dir.StartsWith($r.Ruta)) {
            $resto = $dir.Substring($r.Ruta.Length)
            if ($resto) { return $r.Clave + ':' + ($resto -split '\\')[0] }
        }
    }
    return $null
}

$instalados = $null
function Cargar-Instalados {
    $lista = New-Object System.Collections.Generic.List[object]
    $claves = @('HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*', 'HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*')
    foreach ($k in $claves) {
        foreach ($e in @(Get-ItemProperty -Path $k -ErrorAction SilentlyContinue)) {
            if (-not $e.DisplayName) { continue }
            $candidatas = @((Normalizar $e.InstallLocation), (Carpeta-De $e.DisplayIcon), (Carpeta-De $e.UninstallString))
            # Los juegos de Steam, Epic, etc. se desinstalan con el lanzador ("steam.exe steam://uninstall/..."):
            # la carpeta del lanzador no es la del juego, así que solo vale su InstallLocation
            if ([string]$e.UninstallString -match '://') { $candidatas = @((Normalizar $e.InstallLocation)) }
            $dirs = $candidatas |
                Where-Object { $_ -and $genericas -notcontains $_ -and $_ -notlike 'c:\windows\installer*' -and $_ -notlike 'c:\programdata\package cache*' } | Select-Object -Unique
            $lista.Add([pscustomobject]@{
                Nombre = [string]$e.DisplayName; Editor = [string]$e.Publisher; Version = [string]$e.DisplayVersion
                Desinstalar = [string]$e.UninstallString; Oculto = ($e.SystemComponent -eq 1); Dirs = @($dirs)
                Fabricantes = @($dirs | ForEach-Object { Clave-Fabricante $_ } | Where-Object { $_ } | Select-Object -Unique)
            })
        }
    }
    return ,$lista
}

# A qué programa instalado pertenece un ejecutable y cómo quitarlo
$cacheProgramas = @{}
function Identificar([string]$ruta) {
    if (-not $ruta) { return $null }
    if ($cacheProgramas.ContainsKey($ruta)) { return $cacheProgramas[$ruta] }
    if ($script:instalados -eq $null) { $script:instalados = Cargar-Instalados }
    $dir = Normalizar ([IO.Path]::GetDirectoryName($ruta))
    $res = [pscustomobject]@{ Programa = ''; Editor = ''; Version = ''; Como = ''; Comando = ''; Carpeta = [IO.Path]::GetDirectoryName($ruta); Tipo = 'suelto'; Certeza = '' }
    if ($dir -like 'c:\windows\system32\driverstore\filerepository\*') {
        $inf = ($dir.Substring('c:\windows\system32\driverstore\filerepository\'.Length) -split '\\')[0] -replace '_amd64_[0-9a-f]+$', '' -replace '_x86_[0-9a-f]+$', ''
        $res.Programa = 'Controlador (driver): ' + $inf; $res.Tipo = 'controlador'
        $res.Como = 'Va con un controlador: se quita desde el Administrador de dispositivos o con el desinstalador del fabricante.'
    }
    elseif ($dir -like 'c:\windows*') { $res.Programa = 'Windows'; $res.Tipo = 'windows'; $res.Como = 'Es parte de Windows: no se desinstala.' }
    elseif ($dir -like 'c:\program files\windowsapps\*') {
        $paquete = (($dir.Substring('c:\program files\windowsapps\'.Length) -split '\\')[0] -split '_')[0]
        $res.Programa = 'App de Microsoft Store: ' + $paquete; $res.Tipo = 'store'
        $res.Como = 'Configuración > Aplicaciones > Aplicaciones instaladas > busca la app > Desinstalar.'
        $res.Comando = 'Get-AppxPackage ' + $paquete + ' | Remove-AppxPackage'
    }
    elseif ($ruta -match '(?i)^[a-z]:\\(xboxgames|xbox)\\([^\\]+)') {
        $res.Programa = 'Juego de Xbox: ' + $matches[2]; $res.Tipo = 'store'
        $res.Como = 'Desde la app Xbox (Mi biblioteca > ... > Desinstalar) o Configuración > Aplicaciones > Aplicaciones instaladas.'
    }
    else {
        # 1) El programa cuya carpeta contiene al ejecutable (la más concreta gana)
        $mejor = $null; $largo = 0
        foreach ($p in $script:instalados) {
            foreach ($d in $p.Dirs) {
                if (($dir -eq $d -or $dir.StartsWith($d + '\')) -and ($d.Length -gt $largo -or ($d.Length -eq $largo -and $mejor.Oculto -and -not $p.Oculto))) { $mejor = $p; $largo = $d.Length }
            }
        }
        # 2) Si no, el del mismo fabricante (p. ej. el actualizador de CocCoc está en otra carpeta que el
        #    navegador). Primero con la misma raíz (Archivos de programa, AppData...) y luego con cualquiera.
        if ($mejor -eq $null) {
            $clave = Clave-Fabricante $dir
            if ($clave) {
                $fabricante = $clave.Substring($clave.IndexOf(':') + 1)
                $candidatos = @($script:instalados | Where-Object { $_.Fabricantes -contains $clave })
                if ($candidatos.Count -eq 0) { $candidatos = @($script:instalados | Where-Object { @($_.Fabricantes | Where-Object { $_.EndsWith(':' + $fabricante) }).Count -gt 0 }) }
                if ($candidatos.Count -gt 0) {
                    # Mejor el que se llame como la carpeta que sigue a la del fabricante (p. ej. "NVIDIA app")
                    $siguiente = ''
                    $i = $dir.IndexOf('\' + $fabricante + '\')
                    if ($i -ge 0) { $siguiente = ($dir.Substring($i + $fabricante.Length + 2) -split '\\')[0] }
                    $candidatos = @($candidatos | Sort-Object { if ($siguiente -and $_.Nombre.ToLowerInvariant().Contains($siguiente)) { 0 } else { 1 } }, Oculto)
                    $mejor = $candidatos[0]
                    $otros = @($candidatos | Select-Object -ExpandProperty Nombre -Unique | Where-Object { $_ -ne $mejor.Nombre })
                    $res.Certeza = 'deducido por la carpeta del fabricante'
                    if ($otros.Count -gt 0) { $res.Certeza += '; también podría ser: ' + (@($otros | Select-Object -First 3) -join ', ') }
                }
            }
        }
        if ($mejor -ne $null) {
            $res.Programa = $mejor.Nombre; $res.Editor = $mejor.Editor; $res.Version = $mejor.Version; $res.Comando = $mejor.Desinstalar; $res.Tipo = 'instalado'
            if ($mejor.Dirs.Count -gt 0) { $res.Carpeta = $mejor.Dirs[0] }
            if ($mejor.Desinstalar -match 'steam://uninstall') { $res.Como = 'Desde Steam: Biblioteca > clic derecho en el juego > Administrar > Desinstalar.' }
            elseif ($mejor.Oculto) { $res.Como = 'Es un componente oculto de otro programa: se quita al desinstalar el programa principal.' }
            else { $res.Como = 'Configuración > Aplicaciones > Aplicaciones instaladas > busca «' + $mejor.Nombre + '» > Desinstalar.' }
        }
        else {
            $res.Programa = '(no figura como programa instalado)'
            $res.Como = 'No tiene desinstalador registrado: puede ser un programa portátil o haberlo dejado otro. Para quitarlo, ciérralo y borra su carpeta, solo si sabes qué es.'
            if ($ruta -match '(?i)\\AppData\\Local\\Temp\\') { $res.Como = 'Se ejecutó desde la carpeta temporal: revísalo con el antivirus antes de nada.' }
        }
    }
    $cacheProgramas[$ruta] = $res
    return $res
}

# Lista de hallazgos (grave, atención, info, bien) en HTML
function Html-Hallazgos($lista) {
    $etiquetas = @{ grave = 'Grave'; atencion = 'Atención'; info = 'Info'; ok = 'Bien' }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<ul class="hallazgos">')
    foreach ($h in @($lista)) { [void]$sb.Append('<li class="' + $h.Nivel + '"><span class="chip">' + $etiquetas[[string]$h.Nivel] + '</span>' + (Hx $h.Texto) + '</li>') }
    [void]$sb.Append('</ul>')
    return $sb.ToString()
}

function Texto-Programa($id) {
    if ($id -eq $null) { return '' }
    $t = $id.Programa
    if ($id.Editor) { $t += ', de ' + $id.Editor }
    if ($id.Certeza) { $t += ' (' + $id.Certeza + ')' }
    return $t
}

# Eventos de Windows relacionados con energía, hardware y bloqueos en un intervalo
function Eventos-Windows([datetime]$desde, [datetime]$hasta) {
    $lista = New-Object System.Collections.Generic.List[object]
    $filtros = @(
        @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-Kernel-Power'; Id = 41 },
        @{ LogName = 'System'; ProviderName = 'EventLog'; Id = 6008 },
        @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-WHEA-Logger' },
        @{ LogName = 'System'; ProviderName = 'Display' },
        @{ LogName = 'System'; ProviderName = 'nvlddmkm' },
        @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-Kernel-Processor-Power'; Id = 37 },
        @{ LogName = 'Application'; ProviderName = 'Application Error'; Id = 1000 },
        @{ LogName = 'Application'; ProviderName = 'Windows Error Reporting'; Id = 1001 }
    )
    foreach ($fh in $filtros) {
        $fh.StartTime = $desde
        $fh.EndTime = $hasta
        try {
            foreach ($e in Get-WinEvent -FilterHashtable $fh -ErrorAction Stop) {
                $d = Describir-Evento $e $desde
                if ($d -ne $null) { $lista.Add($d) }
            }
        }
        catch { }
    }
    return ,$lista
}

function Describir-Evento($e, [datetime]$inicioSesion) {
    $msg = [string]$e.Message
    $primera = (($msg -split "`r?`n") | Where-Object { $_.Trim() } | Select-Object -First 1)
    $nivel = 'atencion'
    $texto = $primera
    switch ($e.ProviderName) {
        'Microsoft-Windows-Kernel-Power' { $nivel = 'grave'; $texto = 'Apagado brusco: el equipo perdió la energía sin apagarse (Kernel-Power 41)' }
        'EventLog' { $texto = 'Windows registró que el apagado anterior fue inesperado (6008)' }
        'Microsoft-Windows-WHEA-Logger' { $nivel = 'grave'; $texto = 'Error de hardware (WHEA): ' + $primera }
        'Display' { $texto = 'El controlador de la GPU dejó de responder y se recuperó: ' + $primera }
        'nvlddmkm' { $texto = 'Error del controlador NVIDIA: ' + $primera }
        'Microsoft-Windows-Kernel-Processor-Power' { $texto = 'El firmware limitó la velocidad del procesador: ' + $primera }
        'Application Error' {
            $app = ''; $cod = ''
            try { $app = [string]$e.Properties[0].Value; $cod = [string]$e.Properties[6].Value } catch { }
            $texto = 'Se cerró por un error: ' + $app + $(if ($cod) { ' (código ' + $cod + ')' } else { '' })
        }
        'Windows Error Reporting' {
            $nombre = ''
            if ($msg -match '(Nombre de evento|Event Name):\s*(\S+)') { $nombre = $matches[2] }
            if ($nombre -ne 'LiveKernelEvent' -and $nombre -notlike 'AppHang*') { return $null }   # los APPCRASH ya salen como Application Error
            $p1 = ''
            if ($msg -match 'P1:\s*(\S+)') { $p1 = $matches[1] }
            if ($nombre -like 'AppHang*') {
                $texto = 'Un programa dejó de responder: ' + $p1
            }
            else {
                $que = 'bloqueo de hardware o del controlador (código ' + $p1 + ')'
                if ($p1 -eq '141' -or $p1 -eq '117') { $que = 'la GPU dejó de responder y se reinició (código ' + $p1 + ')' }
                $texto = 'Informe de ' + $que
                if ($msg -match '-(\d{8})-\d{4}\.dmp') {
                    $fechaDmp = [datetime]::ParseExact($matches[1], 'yyyyMMdd', $inv)
                    if ($fechaDmp -lt $inicioSesion.Date) {
                        $nivel = 'info'
                        $texto = 'Windows reintentó enviar un informe antiguo, del ' + $fechaDmp.ToString('dd/MM/yyyy') + ': ' + $que + '. No es un fallo nuevo.'
                    }
                }
            }
        }
    }
    return [pscustomobject]@{ T = $e.TimeCreated; Hora = (Corta $e.TimeCreated); Origen = ($e.ProviderName -replace '^Microsoft-Windows-', ''); Id = $e.Id; Nivel = $nivel; Texto = $texto }
}

# ------------------------------------------------------------------ análisis de una sesión

function Analizar-Sesion($ses) {
    $r = $ses.Ruta
    $hallazgos = New-Object System.Collections.Generic.List[object]
    $kpis = New-Object System.Collections.Generic.List[object]
    $detalle = New-Object System.Text.StringBuilder
    function Hallazgo([string]$nivel, [string]$texto) { $hallazgos.Add([pscustomobject]@{ Nivel = $nivel; Texto = $texto; I = $hallazgos.Count }) }
    function Kpi([string]$etiqueta, [string]$valor, [string]$nota, [string]$nivel) { $kpis.Add([pscustomobject]@{ Etiqueta = $etiqueta; Valor = $valor; Nota = $nota; Nivel = $nivel }) }
    function Seccion([string]$titulo, [string]$html) { [void]$detalle.Append('<details><summary>' + (Hx $titulo) + '</summary><div class="cuerpo">' + $html + '</div></details>') }
    # Sesión sin datos que analizar: solo el motivo
    function Sin-Datos([string]$motivo) {
        Hallazgo 'grave' $motivo
        Hallazgo $nivelCierre ('Final de la sesión: ' + $cierre + '.')
        return [pscustomobject]@{
            Nombre = $ses.Nombre; Inicio = $ses.Inicio; Fin = $ses.Fin; Duracion = 0; Cierre = $cierre; NivelCierre = $nivelCierre; Abrupto = $abrupto
            Hallazgos = @($hallazgos); Kpis = @(); Resumen = (Html-Hallazgos $hallazgos); Detalle = ''; PctIni = -1; PctFin = -1; Juegos = @()
            SinBateria = $false; Salud = $NaN
        }
    }

    # --- info.txt y FIN_DE_SESION.txt
    $info = @{}
    $rutaInfo = Join-Path $r 'info.txt'
    if (Test-Path -LiteralPath $rutaInfo) {
        foreach ($l in [IO.File]::ReadAllLines($rutaInfo, [Text.Encoding]::UTF8)) {
            if ($l -match '^([^:=]{2,40}):\s*(.*)$') { if (-not $info.ContainsKey($matches[1])) { $info[$matches[1]] = $matches[2] } }
        }
    }
    $esAdmin = ([string]$info['Permisos']) -like 'administrador*'
    $intervalo = 1; $intProc = 3
    if ([string]$info['Muestreo'] -match 'cada (\d+) s; procesos y GPU por proceso cada (\d+) s') { $intervalo = [int]$matches[1]; $intProc = [int]$matches[2] }
    $mhzBase = 2592.0
    if ([string]$info['CPU'] -match 'base (\d+) MHz') { $mhzBase = [double]$matches[1] }

    $rutaFin = Join-Path $r 'FIN_DE_SESION.txt'
    $finLineas = @()
    if (Test-Path -LiteralPath $rutaFin) { $finLineas = [IO.File]::ReadAllLines($rutaFin, [Text.Encoding]::UTF8) }
    $abrupto = $false
    $nivelCierre = 'ok'
    if ($finLineas.Count -gt 0 -and $finLineas[0] -like 'Cierre limpio*') {
        $cierre = 'Cerrado correctamente (' + ($finLineas[0] -replace '^Cierre limpio del monitor:\s*', '') + ')'
    }
    elseif ($finLineas.Count -gt 0) {
        $clasif = (($finLineas | Where-Object { $_ -like 'Clasificación:*' } | Select-Object -First 1) -replace '^Clasificación:\s*', '')
        $cierre = 'No se cerró bien: ' + $clasif
        $abrupto = $clasif -like 'APAGADO BRUSCO*'
        $nivelCierre = 'atencion'
        if ($abrupto) { $nivelCierre = 'grave' }
    }
    elseif ($ses.EnCurso) { $cierre = 'En curso: el monitor sigue grabando'; $nivelCierre = 'info' }
    else { $cierre = 'Terminó sin cierre limpio y aún no se ha revisado: abre el monitor y vuelve a generar el informe'; $nivelCierre = 'atencion' }

    # --- eventos.csv
    $ev = Leer-Tabla (Join-Path $r 'eventos.csv')
    $eH = $ev.Col['fecha_hora']; $eTipo = $ev.Col['tipo']; $eDet = $ev.Col['detalle']
    if ($eH -eq $null) { $ev.Filas.Clear() }

    # --- sistema.csv: una pasada leyendo línea a línea
    $cs = Abrir-Csv (Join-Path $r 'sistema.csv')
    if ($cs -eq $null) { return (Sin-Datos 'La sesión no tiene sistema.csv: el monitor no llegó a grabar.') }
    $c = $cs.Col
    function Ix([string]$nombre) { if ($c.ContainsKey($nombre)) { return [int]$c[$nombre] } return -1 }
    $iT = Ix 'fecha_hora'; $iAc = Ix 'cargador'; $iCarg = Ix 'cargando'; $iPct = Ix 'bateria_pct_windows'; $iCap = Ix 'capacidad_mwh'
    $iFcc = Ix 'capacidad_completa_mwh'; $iVolt = Ix 'voltaje_mv'; $iW = Ix 'cpu_mas_gpu_w'; $iCpuW = Ix 'cpu_paquete_w'; $iMhz = Ix 'cpu_mhz'
    $iGT = Ix 'gpu_temp_c'; $iGW = Ix 'gpu_w'; $iRaz = Ix 'gpu_razones'; $iRam = Ix 'ram_libre_mb'; $iCom = Ix 'ram_comprometida_pct'
    $iJ = Ix 'juego'; $iFps = Ix 'juego_fps'; $iAcpi = Ix 'temp_acpi_c'; $iOk = Ix 'bateria_ok'

    $lTicks = New-Object 'System.Collections.Generic.List[long]'
    $lW = New-Object 'System.Collections.Generic.List[double]'
    $lAc = New-Object 'System.Collections.Generic.List[bool]'
    $cola = New-Object 'System.Collections.Generic.Queue[string[]]'
    $huecos = New-Object System.Collections.Generic.List[object]
    $cambiosFcc = New-Object System.Collections.Generic.List[string]
    $juegos = New-Object System.Collections.Generic.List[object]
    $ventanas = [ordered]@{}
    $razones = @{}
    $tick20 = [TimeSpan]::FromMinutes(20).Ticks
    $x = 0.0
    $t0 = $null; $tPrev = $null; $tUlt = $null
    $segHuecos = 0.0; $segAc = 0; $segBat = 0; $segCarga = 0; $segBatMal = 0; $segSinCargar = 0
    $pctIni = -1; $pctFin = -1; $pctMin = 101; $pctMax = -1; $pctSinCargarMin = 101
    $capIni = $NaN; $capFin = $NaN; $capPrev = $NaN; $perdidoAc = 0.0; $perdidoBat = 0.0; $ganado = 0.0
    $fccIni = $NaN; $fccPrev = $NaN
    $voltMin = [double]::MaxValue; $voltMax = 0.0
    $sumW = 0.0; $nW = 0; $maxW = 0.0; $maxCpuW = 0.0; $maxMhz = 0.0
    $maxGT = 0.0; $segGT86 = 0; $maxAcpi = 0.0
    $ramMin = [double]::MaxValue; $ramMinT = $null; $segRam500 = 0; $comMax = 0.0
    $jAct = ''; $jIni = $null; $jFin = $null; $jSumW = 0.0; $jNW = 0; $jMaxGT = 0.0; $jSumFps = 0.0; $jNFps = 0

    try {
        while (($linea = $cs.Lector.ReadLine()) -ne $null) {
            if ($linea.Length -lt 30) { continue }
            if ($linea.IndexOf('"') -ge 0) { $f = Dividir $linea } else { $f = $linea.Split(',') }
            if ($f.Length -lt $cs.Columnas) { continue }   # línea cortada por un apagado brusco
            $tm = [datetime]::MinValue
            if (-not [datetime]::TryParseExact($f[$iT], $fmtHora, $inv, [Globalization.DateTimeStyles]::None, [ref]$tm)) { continue }
            if ($t0 -eq $null) { $t0 = $tm; $tPrev = $tm }
            $dt = ($tm - $tPrev).TotalSeconds
            if ($dt -gt 3 * $intervalo + 1) {
                $huecos.Add([pscustomobject]@{ Desde = (Corta $tPrev); Hasta = (Corta $tm); Duración = (Dur $dt) })
                $segHuecos += $dt - $intervalo
            }
            $tPrev = $tm; $tUlt = $tm
            $lTicks.Add($tm.Ticks)
            $ac = $f[$iAc] -eq '1'
            $lAc.Add($ac)
            if ($ac) { $segAc += $intervalo } else { $segBat += $intervalo }
            $carg = $f[$iCarg] -eq '1'
            if ($carg) { $segCarga += $intervalo }
            if ($iOk -ge 0 -and $f[$iOk] -eq '0') { $segBatMal += $intervalo }

            $pct = -1
            if ([int]::TryParse($f[$iPct], [ref]$pct)) {
                if ($pctIni -lt 0) { $pctIni = $pct }
                $pctFin = $pct
                if ($pct -lt $pctMin) { $pctMin = $pct }
                if ($pct -gt $pctMax) { $pctMax = $pct }
                if ($ac -and -not $carg -and $pct -lt 95) { $segSinCargar += $intervalo; if ($pct -lt $pctSinCargarMin) { $pctSinCargarMin = $pct } }
            }
            $cap = $NaN
            if ([double]::TryParse($f[$iCap], $estilo, $inv, [ref]$x)) { $cap = $x }
            if (-not [double]::IsNaN($cap)) {
                if ([double]::IsNaN($capIni)) { $capIni = $cap }
                if (-not [double]::IsNaN($capPrev)) {
                    $d = $cap - $capPrev
                    if ($d -lt 0) { if ($ac) { $perdidoAc -= $d } else { $perdidoBat -= $d } }
                    elseif ($d -gt 0) { $ganado += $d }
                }
                $capPrev = $cap; $capFin = $cap
            }
            if ([double]::TryParse($f[$iFcc], $estilo, $inv, [ref]$x)) {
                if ([double]::IsNaN($fccIni)) { $fccIni = $x }
                if (-not [double]::IsNaN($fccPrev) -and $x -ne $fccPrev) { $cambiosFcc.Add((Corta $tm) + ': ' + (Fmt $fccPrev) + ' → ' + (Fmt $x) + ' mWh') }
                $fccPrev = $x
            }
            if ([double]::TryParse($f[$iVolt], $estilo, $inv, [ref]$x)) { if ($x -lt $voltMin) { $voltMin = $x }; if ($x -gt $voltMax) { $voltMax = $x } }
            $w = $NaN
            if ([double]::TryParse($f[$iW], $estilo, $inv, [ref]$x)) { $w = $x; $sumW += $x; $nW++; if ($x -gt $maxW) { $maxW = $x } }
            $lW.Add($w)
            if ([double]::TryParse($f[$iCpuW], $estilo, $inv, [ref]$x) -and $x -gt $maxCpuW) { $maxCpuW = $x }
            if ([double]::TryParse($f[$iMhz], $estilo, $inv, [ref]$x) -and $x -gt $maxMhz) { $maxMhz = $x }
            $gt = $NaN
            if ([double]::TryParse($f[$iGT], $estilo, $inv, [ref]$x)) { $gt = $x; if ($x -gt $maxGT) { $maxGT = $x }; if ($x -ge 86) { $segGT86 += $intervalo } }
            if ([double]::TryParse($f[$iAcpi], $estilo, $inv, [ref]$x) -and $x -gt $maxAcpi) { $maxAcpi = $x }
            $rz = $f[$iRaz]
            if ($rz -ne '' -and $rz -ne 'reposo') { $razones[$rz] = $intervalo + [int]$razones[$rz] }
            if ([double]::TryParse($f[$iRam], $estilo, $inv, [ref]$x)) {
                if ($x -lt $ramMin) { $ramMin = $x; $ramMinT = $tm }
                if ($x -lt 500) { $segRam500 += $intervalo }
            }
            if ([double]::TryParse($f[$iCom], $estilo, $inv, [ref]$x) -and $x -gt $comMax) { $comMax = $x }
            $fps = $NaN
            if ($iFps -ge 0 -and [double]::TryParse($f[$iFps], $estilo, $inv, [ref]$x)) { $fps = $x }

            # Tramos de juego
            $j = $f[$iJ]
            if ($j -ne $jAct) {
                if ($jAct -ne '') { $juegos.Add([pscustomobject]@{ Juego = $jAct; Desde = $jIni; Hasta = $jFin; SumW = $jSumW; NW = $jNW; MaxGT = $jMaxGT; SumFps = $jSumFps; NFps = $jNFps }) }
                $jAct = $j; $jIni = $tm; $jSumW = 0.0; $jNW = 0; $jMaxGT = 0.0; $jSumFps = 0.0; $jNFps = 0
            }
            $jFin = $tm
            if ($jAct -ne '') {
                if (-not [double]::IsNaN($w)) { $jSumW += $w; $jNW++ }
                if ($gt -gt $jMaxGT) { $jMaxGT = $gt }
                if (-not [double]::IsNaN($fps)) { $jSumFps += $fps; $jNFps++ }
            }

            # Ventanas de 20 minutos (clave de texto: con un número el diccionario lo tomaría por una posición)
            $vn = [long][math]::Floor($tm.Ticks / $tick20)
            $vk = $vn.ToString()
            $v = $ventanas[$vk]
            if ($v -eq $null) {
                $v = @{ Inicio = (New-Object DateTime ($vn * $tick20)); CapIni = $cap; CapFin = $cap; SumW = 0.0; NW = 0; MaxW = 0.0; MaxGT = 0.0; SumFps = 0.0; NFps = 0; Juegos = @{}; SumMa = 0.0; NMa = 0 }
                $ventanas[$vk] = $v
            }
            if (-not [double]::IsNaN($cap)) { if ([double]::IsNaN($v.CapIni)) { $v.CapIni = $cap }; $v.CapFin = $cap }
            if (-not [double]::IsNaN($w)) { $v.SumW = $v.SumW + $w; $v.NW = $v.NW + 1; if ($w -gt $v.MaxW) { $v.MaxW = $w } }
            if ($gt -gt $v.MaxGT) { $v.MaxGT = $gt }
            if (-not [double]::IsNaN($fps)) { $v.SumFps = $v.SumFps + $fps; $v.NFps = $v.NFps + 1 }
            if ($j -ne '') { $v.Juegos[$j] = 1 + [int]$v.Juegos[$j] }

            $cola.Enqueue($f)
            if ($cola.Count -gt 30) { [void]$cola.Dequeue() }
        }
    }
    finally { $cs.Lector.Dispose() }
    if ($jAct -ne '') { $juegos.Add([pscustomobject]@{ Juego = $jAct; Desde = $jIni; Hasta = $jFin; SumW = $jSumW; NW = $jNW; MaxGT = $jMaxGT; SumFps = $jSumFps; NFps = $jNFps }) }

    $n = $lTicks.Count
    if ($n -lt 2) { return (Sin-Datos 'La sesión casi no tiene muestras: el monitor se cerró enseguida.') }
    $durSeg = ($tUlt - $t0).TotalSeconds
    # Un PC de escritorio (o un portátil sin batería puesta) no tiene datos de batería
    $sinBateria = ([string]$info['Batería']) -like 'no tiene*' -or ($pctIni -lt 0 -and [double]::IsNaN($capIni))
    $esperadas = [math]::Floor($durSeg / $intervalo) + 1
    $cobertura = [math]::Min(100, 100.0 * $n / $esperadas)

    # --- datos de MSI (solo sesiones con administrador): corriente y temperatura reales de la batería
    $hayMsi = $false
    $snap = New-Object System.Collections.Generic.List[object]
    $crudo = [ordered]@{}
    $significado = @{
        'MSI_Master_Battery|1' = 'Capacidad de diseño (mAh)'; 'MSI_Master_Battery|2' = 'Voltaje de diseño (mV)'
        'MSI_Master_Battery|6' = 'Carga (%)'; 'MSI_Master_Battery|7' = 'Capacidad completa según el chip (mAh)'
        'MSI_Master_Battery|8' = 'Corriente (mA; negativa = se descarga)'; 'MSI_Master_Battery|9' = 'Carga restante (mAh)'
        'MSI_Master_Battery|10' = 'Voltaje (mV)'; 'MSI_Master_Battery|11' = 'Temperatura de la batería (décimas de kelvin)'
        'MSI_CPU|1' = 'Temperatura de la CPU según el EC (°C)'; 'MSI_CPU|2' = 'Ventilador de la CPU (%)'
        'MSI_VGA|1' = 'Temperatura de la GPU según el EC (°C)'; 'MSI_VGA|2' = 'Ventilador de la GPU (%)'
    }
    $claveCampo = @{
        'MSI_Master_Battery|1' = 'Diseno'; 'MSI_Master_Battery|6' = 'Pct'; 'MSI_Master_Battery|7' = 'Fcc'; 'MSI_Master_Battery|8' = 'Ma'
        'MSI_Master_Battery|9' = 'Rem'; 'MSI_Master_Battery|10' = 'Mv'; 'MSI_Master_Battery|11' = 'Temp'
        'MSI_CPU|1' = 'CpuC'; 'MSI_CPU|2' = 'CpuFan'; 'MSI_VGA|1' = 'GpuC'; 'MSI_VGA|2' = 'GpuFan'
    }
    $cm = Abrir-Csv (Join-Path $r 'msi_wmi.csv')
    if ($cm -ne $null) {
        $act = @{}
        foreach ($k in $claveCampo.Values) { $act[$k] = $NaN }
        $mH = $cm.Col['fecha_hora']; $mC = $cm.Col['clase']; $mI = $cm.Col['instancia']; $mP = $cm.Col['propiedad']; $mV = $cm.Col['valor']
        $hPrev = $null
        try {
            while (($linea = $cm.Lector.ReadLine()) -ne $null) {
                $f = Dividir $linea
                if ($f.Length -lt $cm.Columnas) { continue }
                $h = $f[$mH]
                if ($hPrev -ne $null -and $h -ne $hPrev) {
                    $o = [pscustomobject]@{ T = [datetime]::ParseExact($hPrev, $fmtHora, $inv).Ticks; Diseno = $act.Diseno; Pct = $act.Pct; Fcc = $act.Fcc; Ma = $act.Ma; Rem = $act.Rem; Mv = $act.Mv; Temp = $act.Temp; CpuC = $act.CpuC; CpuFan = $act.CpuFan; GpuC = $act.GpuC; GpuFan = $act.GpuFan }
                    $snap.Add($o)
                }
                $hPrev = $h
                if ($f[$mP] -eq '(error)') { continue }
                $inst = $f[$mI]
                $clave = $f[$mC] + '|' + $inst.Substring($inst.LastIndexOf('_') + 1)
                $val = Num $f[$mV]
                $cr = $crudo[$clave]
                if ($cr -eq $null) { $cr = @{ Primero = $f[$mV]; Ultimo = $f[$mV]; Min = $val; Max = $val; Cambios = 0 }; $crudo[$clave] = $cr }
                $cr.Ultimo = $f[$mV]; $cr.Cambios = $cr.Cambios + 1
                if ($val -lt $cr.Min) { $cr.Min = $val }
                if ($val -gt $cr.Max) { $cr.Max = $val }
                if ($claveCampo.ContainsKey($clave)) { $act[$claveCampo[$clave]] = $val }
            }
        }
        finally { $cm.Lector.Dispose() }
        if ($hPrev -ne $null) { $snap.Add([pscustomobject]@{ T = [datetime]::ParseExact($hPrev, $fmtHora, $inv).Ticks; Diseno = $act.Diseno; Pct = $act.Pct; Fcc = $act.Fcc; Ma = $act.Ma; Rem = $act.Rem; Mv = $act.Mv; Temp = $act.Temp; CpuC = $act.CpuC; CpuFan = $act.CpuFan; GpuC = $act.GpuC; GpuFan = $act.GpuFan }) }
        $hayMsi = $snap.Count -gt 2 -and -not [double]::IsNaN($snap[$snap.Count - 1].Ma)
    }

    # Corriente real de la batería frente al consumo de CPU+GPU de los 10 s anteriores
    $bandas = [ordered]@{}
    foreach ($b in '< 40 W', '40–50 W', '50–60 W', '60–70 W', '70–80 W', '80–90 W', '≥ 90 W') { $bandas[$b] = @{ N = 0; SumMa = 0.0; MinMa = 0.0; NDesc = 0 } }
    $mahAc = 0.0; $mahBat = 0.0; $mahCarga = 0.0; $segDescAc = 0.0; $segCargaMsi = 0.0
    $tempMin = $NaN; $tempMax = $NaN; $maPeor = 0.0; $cpuCMax = $NaN; $gpuCMax = $NaN; $cpuFanMax = $NaN; $gpuFanMax = $NaN
    $umbral = ''
    if ($hayMsi) {
        $jx = 0
        $diez = [TimeSpan]::FromSeconds(10).Ticks
        for ($q = 0; $q -lt $snap.Count; $q++) {
            $s = $snap[$q]
            $T = $s.T
            while ($jx -lt $n -and $lTicks[$jx] -le $T) { $jx++ }
            $suma = 0.0; $cnt = 0; $b = $jx - 1
            while ($b -ge 0 -and $lTicks[$b] -gt $T - $diez) { if (-not [double]::IsNaN($lW[$b])) { $suma += $lW[$b]; $cnt++ }; $b-- }
            $acAhora = $jx -gt 0 -and $lAc[$jx - 1]
            $dtS = 10.0
            if ($q + 1 -lt $snap.Count) { $dtS = [math]::Min(30.0, ($snap[$q + 1].T - $T) / 1e7) }
            $ma = $s.Ma
            if (-not [double]::IsNaN($ma)) {
                if ($ma -lt 0) {
                    if ($acAhora) { $mahAc += -$ma * $dtS / 3600; $segDescAc += $dtS } else { $mahBat += -$ma * $dtS / 3600 }
                    if ($ma -lt $maPeor) { $maPeor = $ma }
                }
                elseif ($ma -gt 0) { $mahCarga += $ma * $dtS / 3600; $segCargaMsi += $dtS }
                if ($cnt -gt 0 -and $acAhora) {
                    $wm = $suma / $cnt
                    $nb = '≥ 90 W'
                    if ($wm -lt 40) { $nb = '< 40 W' } elseif ($wm -lt 50) { $nb = '40–50 W' } elseif ($wm -lt 60) { $nb = '50–60 W' } elseif ($wm -lt 70) { $nb = '60–70 W' } elseif ($wm -lt 80) { $nb = '70–80 W' } elseif ($wm -lt 90) { $nb = '80–90 W' }
                    $bd = $bandas[$nb]
                    $bd.N = $bd.N + 1; $bd.SumMa = $bd.SumMa + $ma
                    if ($ma -lt $bd.MinMa) { $bd.MinMa = $ma }
                    if ($ma -lt 0) { $bd.NDesc = $bd.NDesc + 1 }
                }
                $vk = ([long][math]::Floor($T / $tick20)).ToString()
                if ($ventanas.Contains($vk)) { $vv = $ventanas[$vk]; $vv.SumMa = $vv.SumMa + $ma; $vv.NMa = $vv.NMa + 1 }
            }
            $tc = $s.Temp / 10.0 - 273.15
            if (-not [double]::IsNaN($tc) -and $tc -gt -50) {
                if ([double]::IsNaN($tempMin) -or $tc -lt $tempMin) { $tempMin = $tc }
                if ([double]::IsNaN($tempMax) -or $tc -gt $tempMax) { $tempMax = $tc }
            }
            if (-not [double]::IsNaN($s.CpuC) -and ([double]::IsNaN($cpuCMax) -or $s.CpuC -gt $cpuCMax)) { $cpuCMax = $s.CpuC }
            if (-not [double]::IsNaN($s.GpuC) -and ([double]::IsNaN($gpuCMax) -or $s.GpuC -gt $gpuCMax)) { $gpuCMax = $s.GpuC }
            if (-not [double]::IsNaN($s.CpuFan) -and ([double]::IsNaN($cpuFanMax) -or $s.CpuFan -gt $cpuFanMax)) { $cpuFanMax = $s.CpuFan }
            if (-not [double]::IsNaN($s.GpuFan) -and ([double]::IsNaN($gpuFanMax) -or $s.GpuFan -gt $gpuFanMax)) { $gpuFanMax = $s.GpuFan }
        }
        foreach ($nb in $bandas.Keys) { $bd = $bandas[$nb]; if ($umbral -eq '' -and $bd.N -ge 6 -and $bd.NDesc / $bd.N -ge 0.5) { $umbral = $nb } }
    }

    # --- fps.csv
    $fpsPorProceso = @{}
    $cf = Abrir-Csv (Join-Path $r 'fps.csv')
    if ($cf -ne $null) {
        $fN = $cf.Col['nombre']; $fF = $cf.Col['fps']; $fM = $cf.Col['frametime_max_ms']
        try {
            while (($linea = $cf.Lector.ReadLine()) -ne $null) {
                if ($linea.IndexOf('"') -ge 0) { $f = Dividir $linea } else { $f = $linea.Split(',') }
                if ($f.Length -lt $cf.Columnas) { continue }
                $nom = $f[$fN]
                $o = $fpsPorProceso[$nom]
                if ($o -eq $null) { $o = @{ Fps = New-Object 'System.Collections.Generic.List[double]'; Lentos = 0; Peor = 0.0 }; $fpsPorProceso[$nom] = $o }
                if ([double]::TryParse($f[$fF], $estilo, $inv, [ref]$x)) { $o.Fps.Add($x) }
                if ([double]::TryParse($f[$fM], $estilo, $inv, [ref]$x)) { if ($x -gt 50) { $o.Lentos = $o.Lentos + 1 }; if ($x -gt $o.Peor) { $o.Peor = $x } }
            }
        }
        finally { $cf.Lector.Dispose() }
    }
    $tablaFps = foreach ($nom in $fpsPorProceso.Keys) {
        $o = $fpsPorProceso[$nom]
        if ($o.Fps.Count -eq 0) { continue }
        $orden = $o.Fps.ToArray(); [Array]::Sort($orden)
        $media = ($orden | Measure-Object -Average).Average
        [pscustomobject]@{ Proceso = $nom; 'Tiempo dibujando' = (Dur ($o.Fps.Count * $intervalo)); 'FPS medio' = (Fmt $media 0); 'FPS en el 5 % peor' = (Fmt $orden[[int][math]::Floor($orden.Length * 0.05)] 0); 'Segundos con tirones (>50 ms)' = $o.Lentos; 'Peor cuadro' = (Fmt $o.Peor 0 ' ms'); _N = $o.Fps.Count; _Media = $media }
    }
    $tablaFps = @($tablaFps | Sort-Object _N -Descending)

    # --- ubicación de cada programa (las sesiones antiguas solo la tienen para los procesos que se abrieron)
    $rutasPorNombre = @{}
    foreach ($archivo in 'procesos_al_inicio.csv', 'rutas_procesos.csv', 'procesos_inicio_fin.csv', 'procesos_nuevos.csv') {
        $tr = Leer-Tabla (Join-Path $r $archivo)
        if (-not $tr.Col.ContainsKey('nombre') -or -not $tr.Col.ContainsKey('ruta')) { continue }
        $cN = $tr.Col['nombre']; $cR = $tr.Col['ruta']
        foreach ($f in $tr.Filas) {
            $nom = $f[$cN]; $ru = $f[$cR]
            if (-not $nom -or -not $ru) { continue }
            $lr = $rutasPorNombre[$nom]
            if ($lr -eq $null) { $lr = New-Object System.Collections.Generic.List[string]; $rutasPorNombre[$nom] = $lr }
            if (-not $lr.Contains($ru)) { $lr.Add($ru) }
        }
    }
    $hayRutas = Test-Path -LiteralPath (Join-Path $r 'rutas_procesos.csv')
    function Ubicacion([string]$nombre) {
        $lr = $rutasPorNombre[$nombre]
        if ($lr -eq $null -or $lr.Count -eq 0) {
            if (-not $hayRutas) { return '(no consta: sesión grabada con una versión anterior del monitor)' }
            return '(Windows no dio la ubicación: proceso protegido; con administrador se obtienen casi todas)'
        }
        if ($lr.Count -le 2) { return ($lr -join ' · ') }
        return ($lr[0] + ' · ' + $lr[1] + ' (y ' + ($lr.Count - 2) + ' más)')
    }
    function Programa-De([string]$nombre) {
        $lr = $rutasPorNombre[$nombre]
        if ($lr -eq $null -or $lr.Count -eq 0) { return '' }
        return Texto-Programa (Identificar $lr[0])
    }
    # Qué es, marca, firma y si es de fiar; con varias ubicaciones para el mismo nombre, la peor
    $ordenNivel = @{ grave = 0; atencion = 1; info = 2; ok = 3 }
    function Eval-Nombre([string]$nombre) {
        $lr = $rutasPorNombre[$nombre]
        if ($lr -eq $null -or $lr.Count -eq 0) { return (Evaluar $nombre '') }
        $peor = $null
        foreach ($ru in $lr) {
            $e = Evaluar $nombre $ru
            if ($peor -eq $null -or $ordenNivel[$e.Nivel] -lt $ordenNivel[$peor.Nivel]) { $peor = $e }
        }
        return $peor
    }

    # --- procesos.csv: aplicaciones y procesos en segundo plano
    $grupos = @{}; $fondo = @{}
    $nTot = 0; $sumTotCpu = 0.0; $maxTotCpu = 0.0; $maxTotPriv = 0.0
    $enRamMin = New-Object System.Collections.Generic.List[object]
    $desdeRam = $null; $hastaRam = $null
    if ($ramMinT -ne $null) { $desdeRam = $ramMinT.AddSeconds(-$intProc).ToString($fmtHora, $inv); $hastaRam = $ramMinT.AddSeconds($intProc).ToString($fmtHora, $inv) }
    $cp = Abrir-Csv (Join-Path $r 'procesos.csv')
    if ($cp -ne $null) {
        $pH = $cp.Col['fecha_hora']; $pTipo = $cp.Col['tipo']; $pNom = $cp.Col['nombre']; $pInst = $cp.Col['instancias']; $pCpu = $cp.Col['cpu_pct']; $pPriv = $cp.Col['privada_mb']; $pRam = $cp.Col['ram_mb']
        try {
            while (($linea = $cp.Lector.ReadLine()) -ne $null) {
                if ($linea.IndexOf('"') -ge 0) { $f = Dividir $linea } else { $f = $linea.Split(',') }
                if ($f.Length -lt $cp.Columnas) { continue }
                $tipo = $f[$pTipo]
                $cpu = 0.0; [void][double]::TryParse($f[$pCpu], $estilo, $inv, [ref]$cpu)
                $priv = 0.0; [void][double]::TryParse($f[$pPriv], $estilo, $inv, [ref]$priv)
                if ($tipo -eq 'total') {
                    $nTot++; $sumTotCpu += $cpu
                    if ($cpu -gt $maxTotCpu) { $maxTotCpu = $cpu }
                    if ($priv -gt $maxTotPriv) { $maxTotPriv = $priv }
                    continue
                }
                $nom = $f[$pNom]
                if ($tipo -eq 'grupo') {
                    $g = $grupos[$nom]
                    if ($g -eq $null) { $g = @{ N = 0; SumCpu = 0.0; MaxCpu = 0.0; MaxPriv = 0.0; MaxInst = 0 }; $grupos[$nom] = $g }
                    $g.N = $g.N + 1; $g.SumCpu = $g.SumCpu + $cpu
                    if ($cpu -gt $g.MaxCpu) { $g.MaxCpu = $cpu }
                    if ($priv -gt $g.MaxPriv) { $g.MaxPriv = $priv }
                    $inst = 0; [void][int]::TryParse($f[$pInst], [ref]$inst)
                    if ($inst -gt $g.MaxInst) { $g.MaxInst = $inst }
                    if ($desdeRam -ne $null -and [string]::CompareOrdinal($f[$pH], $desdeRam) -ge 0 -and [string]::CompareOrdinal($f[$pH], $hastaRam) -le 0) {
                        $enRamMin.Add([pscustomobject]@{ Aplicación = $nom; Instancias = $inst; 'Memoria privada' = (Fmt $priv 0 ' MB'); 'En RAM' = ((Fmt (Num $f[$pRam]) 0) + ' MB'); _Priv = $priv })
                    }
                }
                elseif ($tipo -eq 'top') {
                    $g = $fondo[$nom]
                    if ($g -eq $null) { $g = @{ N = 0; SumCpu = 0.0; MaxCpu = 0.0; MaxPriv = 0.0 }; $fondo[$nom] = $g }
                    $g.N = $g.N + 1; $g.SumCpu = $g.SumCpu + $cpu
                    if ($cpu -gt $g.MaxCpu) { $g.MaxCpu = $cpu }
                    if ($priv -gt $g.MaxPriv) { $g.MaxPriv = $priv }
                }
            }
        }
        finally { $cp.Lector.Dispose() }
    }
    $nTotDiv = [math]::Max(1, $nTot)
    $tablaApps = @(foreach ($nom in $grupos.Keys) {
        $g = $grupos[$nom]
        $e = Eval-Nombre $nom
        [pscustomobject]@{ Aplicación = $nom; 'Qué es' = $e.Que; Marca = $e.Marca; 'Firma digital' = $e.Firma; '¿Fiable?' = $e.Veredicto
            'Tiempo abierta' = (Dur ($g.N * $intProc)); 'CPU media' = (Fmt ($g.SumCpu / $nTotDiv) 1 ' %'); 'CPU máxima' = (Fmt $g.MaxCpu 0 ' %'); 'Memoria máx.' = (Fmt $g.MaxPriv 0 ' MB'); 'Procesos' = $g.MaxInst; Ubicación = (Ubicacion $nom); 'Programa instalado' = (Programa-De $nom); _Cpu = $g.SumCpu }
    }) | Sort-Object _Cpu -Descending
    $tablaFondo = @(foreach ($nom in $fondo.Keys) {
        if ($grupos.ContainsKey($nom) -or $nom -eq 'System' -or $nom -eq 'Idle') { continue }
        $g = $fondo[$nom]
        $e = Eval-Nombre $nom
        [pscustomobject]@{ Proceso = $nom; 'Qué es' = $e.Que; Marca = $e.Marca; 'Firma digital' = $e.Firma; '¿Fiable?' = $e.Veredicto
            'Veces entre los que más CPU usaban' = $g.N; 'CPU media' = (Fmt ($g.SumCpu / $nTotDiv) 2 ' %'); 'CPU máxima' = (Fmt $g.MaxCpu 1 ' %'); 'Memoria máx.' = (Fmt $g.MaxPriv 0 ' MB'); Ubicación = (Ubicacion $nom); 'Programa instalado' = (Programa-De $nom); _Cpu = $g.SumCpu }
    }) | Sort-Object _Cpu -Descending

    # --- procesos que se abrieron y cerraron
    $rutaIF = Join-Path $r 'procesos_inicio_fin.csv'
    $antiguo = -not (Test-Path -LiteralPath $rutaIF)
    if ($antiguo) { $rutaIF = Join-Path $r 'procesos_nuevos.csv' }
    $pf = Leer-Tabla $rutaIF
    $lanz = @{}
    $iEvt = -1; $iVida = -1; $iCod = -1
    if ($pf.Col.ContainsKey('evento')) { $iEvt = $pf.Col['evento']; $iVida = $pf.Col['vida_s']; $iCod = $pf.Col['codigo_salida'] }
    $iNom = $pf.Col['nombre']; $iPad = $pf.Col['padre']; $iRuta = $pf.Col['ruta']; $iHora = $pf.Col['fecha_hora']
    $fallos = New-Object System.Collections.Generic.List[object]
    $totalInicios = 0; $totalFugaces = 0
    $iPid = $pf.Col['pid']
    $clavePorPid = @{}
    foreach ($f in $pf.Filas) {
        # Programas con el mismo nombre pero distinta ruta (p. ej. dos updater.exe) van por separado;
        # el cierre no trae ruta, así que se asocia por pid con su inicio
        $nom = $f[$iNom]
        $evt = 'inicio'
        if ($iEvt -ge 0) { $evt = $f[$iEvt] }
        if ($evt -eq 'inicio') { $clave = $nom + '|' + $f[$iRuta]; $clavePorPid[$f[$iPid]] = $clave }
        else { $clave = $clavePorPid[$f[$iPid]]; if (-not $clave -or -not $clave.StartsWith($nom + '|')) { $clave = $nom + '|' } }
        $o = $lanz[$clave]
        if ($o -eq $null) { $o = @{ Nombre = $nom; Inicios = 0; Fugaces = 0; Fallos = 0; Padres = @{}; Ruta = ''; Primera = $f[$iHora] }; $lanz[$clave] = $o }
        if ($evt -eq 'inicio') {
            $o.Inicios = $o.Inicios + 1; $totalInicios++
            $pad = $f[$iPad]; if (-not $pad) { $pad = '(desconocido)' }
            $o.Padres[$pad] = 1 + [int]$o.Padres[$pad]
            if (-not $o.Ruta -and $f[$iRuta]) { $o.Ruta = $f[$iRuta] }
        }
        else {
            $vida = Num $f[$iVida]
            if (-not [double]::IsNaN($vida) -and $vida -lt 2) { $o.Fugaces = $o.Fugaces + 1; $totalFugaces++ }
            $cod = $f[$iCod]
            if ($codigosFallo.ContainsKey($cod)) {
                $o.Fallos = $o.Fallos + 1
                $fallos.Add([pscustomobject]@{ Hora = $f[$iHora].Substring(11, 8); Proceso = $nom; Código = $cod; Significado = $codigosFallo[$cod]; Ubicación = (Ubicacion $nom) })
            }
        }
    }
    $tablaLanz = @(foreach ($clave in $lanz.Keys) {
        $o = $lanz[$clave]
        if ($o.Inicios -eq 0) { continue }
        $padres = ($o.Padres.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 2 | ForEach-Object { $_.Key }) -join ', '
        if ($o.Ruta) { $e = Evaluar $o.Nombre $o.Ruta } else { $e = Eval-Nombre $o.Nombre }   # sin ruta: la que se sepa por otro lado
        $id = Identificar $o.Ruta
        $como = ''
        if ($id -ne $null) { $como = $id.Como }
        [pscustomobject]@{ Programa = $o.Nombre; 'Qué es' = $e.Que; Marca = $e.Marca; 'Firma digital' = $e.Firma; '¿Fiable?' = $e.Veredicto; Veces = $o.Inicios; 'Duraron < 2 s' = $o.Fugaces
            'Lo abrió' = $padres; Ubicación = $o.Ruta; 'Programa instalado' = (Texto-Programa $id); 'Cómo quitarlo' = $como; _N = $o.Inicios }
    }) | Sort-Object _N -Descending

    # --- ¿es de fiar todo lo que se ejecutó? Cada combinación de nombre y ubicación (y los que no tienen ubicación)
    $revision = New-Object System.Collections.Generic.List[object]
    $pares = @{}
    foreach ($nom in $rutasPorNombre.Keys) { foreach ($ru in $rutasPorNombre[$nom]) { $pares[$nom + '|' + $ru] = @($nom, $ru) } }
    foreach ($nom in @($grupos.Keys) + @($fondo.Keys)) {
        if (-not $rutasPorNombre.ContainsKey($nom) -and $nom -ne 'Idle') { $pares[$nom + '|'] = @($nom, '') }
    }
    foreach ($par in $pares.Values) { $revision.Add((Evaluar $par[0] $par[1])) }
    $sospechosos = @($revision | Where-Object { $_.Nivel -eq 'grave' })
    $aRevisar = @($revision | Where-Object { $_.Nivel -eq 'atencion' })
    $conFirma = @($revision | Where-Object { $_.Nivel -eq 'ok' }).Count
    $sinFirmaConocidos = @($revision | Where-Object { $_.Nivel -eq 'info' -and $_.Motivo -like 'no tiene firma digital, pero*' })
    $tablaRevision = @($revision | Sort-Object { $ordenNivel[$_.Nivel] }, Nombre | ForEach-Object {
        [pscustomobject]@{ Programa = $_.Nombre; '¿Fiable?' = $_.Veredicto; 'Qué es' = $_.Que; Marca = $_.Marca; 'Firma digital' = $_.Firma; 'Por qué' = $_.Motivo
            Ubicación = $(if ($_.Ruta) { $_.Ruta } else { '(Windows no dio la ubicación)' }) }
    })

    # Programas instalados a los que pertenece todo lo que se vio ejecutarse (sin contar Windows)
    $porPrograma = @{}
    foreach ($nom in $rutasPorNombre.Keys) {
        foreach ($ru in $rutasPorNombre[$nom]) {
            $id = Identificar $ru
            if ($id -eq $null -or $id.Tipo -eq 'windows') { continue }
            $clave = Texto-Programa $id
            if ($id.Tipo -eq 'suelto') { $clave += ' ' + $id.Carpeta }
            $g = $porPrograma[$clave]
            if ($g -eq $null) { $g = @{ Id = $id; Ejecutables = New-Object System.Collections.Generic.List[string] }; $porPrograma[$clave] = $g }
            if (-not $g.Ejecutables.Contains($nom)) { $g.Ejecutables.Add($nom) }
        }
    }
    $ordenTipo = @{ suelto = 0; instalado = 1; store = 2; controlador = 3 }
    $tablaInstalados = @(foreach ($clave in $porPrograma.Keys) {
        $g = $porPrograma[$clave]; $id = $g.Id
        $tipo = @{ suelto = 'Sin desinstalador'; instalado = 'Programa instalado'; store = 'App de la Store'; controlador = 'Controlador' }[$id.Tipo]
        [pscustomobject]@{ 'Programa instalado' = (Texto-Programa $id); Versión = $id.Version; Tipo = $tipo; Ejecutables = ($g.Ejecutables -join ', '); Carpeta = $id.Carpeta; 'Cómo quitarlo' = $id.Como; 'Comando de desinstalación' = $id.Comando; _O = $ordenTipo[$id.Tipo]; _N = $id.Programa }
    }) | Sort-Object _O, _N

    # --- eventos de Windows durante la sesión (y el arranque siguiente, si se cortó la luz)
    $evWin = Eventos-Windows $t0 $tUlt.AddHours(6)
    $evWin = @($evWin | Where-Object { $_.T -le $tUlt.AddMinutes(2) -or $_.Id -eq 41 -or $_.Id -eq 6008 } | Sort-Object T)

    # --- cronología resumida de eventos.csv
    $crono = New-Object System.Collections.Generic.List[object]
    $consumos = New-Object System.Collections.Generic.List[double]
    $ramMonitor = 0.0
    $estadoFps = ''; $estadoProcesos = ''
    $gpuEp = $null; $batEp = $null
    foreach ($f in $ev.Filas) {
        $tipo = $f[$eTipo]; $det = $f[$eDet]
        $t = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($f[$eH], $fmtHora, $inv, [Globalization.DateTimeStyles]::None, [ref]$t)) { continue }
        if ($tipo -eq 'CONSUMO_MONITOR') {
            if ($det -match 'CPU ([\d\.]+) %, RAM (\d+) MB') { $consumos.Add([double]::Parse($matches[1], $inv)); $ramMonitor = [math]::Max($ramMonitor, [double]$matches[2]) }
        }
        elseif ($tipo -eq 'FPS') { $estadoFps = $det -replace '^[^:]*:\s*', '' }
        elseif ($tipo -eq 'PROCESOS') { $estadoProcesos = $det -replace '^[^:]*:\s*', '' }
        elseif ($tipo -eq 'GPU') {
            # Las limitaciones de la GPU se agrupan en episodios para no llenar la cronología
            if ($det -like 'Limitación por hardware:*') {
                $razon = $det -replace '^Limitación por hardware:\s*', ''
                if ($gpuEp -ne $null -and $gpuEp.Razon -eq $razon -and ($t - $gpuEp.Ultima).TotalSeconds -le 180) { $gpuEp.Veces = $gpuEp.Veces + 1; $gpuEp.Abierta = $t }
                else {
                    if ($gpuEp -ne $null) { $crono.Add([pscustomobject]@{ T = $gpuEp.Desde; Hora = (Corta $gpuEp.Desde); Tipo = 'GPU'; Detalle = ('Limitada por ' + $gpuEp.Razon + ' ' + $gpuEp.Veces + ' veces hasta las ' + $gpuEp.Ultima.ToString('HH:mm:ss') + ' (' + (Dur $gpuEp.Seg) + ' en total)') }) }
                    $gpuEp = [pscustomobject]@{ Razon = $razon; Desde = $t; Ultima = $t; Abierta = $t; Veces = 1; Seg = 0.0 }
                }
            }
            elseif ($gpuEp -ne $null) { $gpuEp.Seg = $gpuEp.Seg + ($t - $gpuEp.Abierta).TotalSeconds; $gpuEp.Ultima = $t }
        }
        elseif ($tipo -eq 'BATERIA' -and $det -match '^(\d+) % -> (\d+) %\s*(.*)$') {
            # Los cambios de porcentaje seguidos en el mismo sentido se agrupan en un tramo
            $de = [int]$matches[1]; $a = [int]$matches[2]; $suf = $matches[3]
            if ($batEp -ne $null -and $batEp.Suf -eq $suf -and $batEp.A -eq $de -and [math]::Sign($a - $de) -eq $batEp.Signo) { $batEp.A = $a; $batEp.Hasta = $t; $batEp.Pasos = $batEp.Pasos + 1 }
            else {
                if ($batEp -ne $null) { $crono.Add([pscustomobject]@{ T = $batEp.Desde; Hora = (Corta $batEp.Desde); Tipo = 'BATERÍA'; Detalle = ($batEp.De.ToString() + ' % → ' + $batEp.A + ' % ' + $batEp.Suf + $(if ($batEp.Pasos -gt 1) { ', hasta las ' + $batEp.Hasta.ToString('HH:mm:ss') } else { '' })) }) }
                $batEp = [pscustomobject]@{ De = $de; A = $a; Suf = $suf; Desde = $t; Hasta = $t; Pasos = 1; Signo = [math]::Sign($a - $de) }
            }
        }
        else { $crono.Add([pscustomobject]@{ T = $t; Hora = (Corta $t); Tipo = $tipo; Detalle = $det }) }
    }
    if ($gpuEp -ne $null) { $crono.Add([pscustomobject]@{ T = $gpuEp.Desde; Hora = (Corta $gpuEp.Desde); Tipo = 'GPU'; Detalle = ('Limitada por ' + $gpuEp.Razon + ' ' + $gpuEp.Veces + ' veces hasta las ' + $gpuEp.Ultima.ToString('HH:mm:ss') + ' (' + (Dur $gpuEp.Seg) + ' en total)') }) }
    if ($batEp -ne $null) { $crono.Add([pscustomobject]@{ T = $batEp.Desde; Hora = (Corta $batEp.Desde); Tipo = 'BATERÍA'; Detalle = ($batEp.De.ToString() + ' % → ' + $batEp.A + ' % ' + $batEp.Suf + $(if ($batEp.Pasos -gt 1) { ', hasta las ' + $batEp.Hasta.ToString('HH:mm:ss') } else { '' })) }) }
    $crono = @($crono | Sort-Object T)

    # ================================================================== hallazgos

    Hallazgo $nivelCierre ('Final de la sesión: ' + $cierre + '.')
    if ($huecos.Count -gt 0) { Hallazgo 'atencion' ('Hubo ' + $huecos.Count + ' huecos sin muestras (' + (Dur $segHuecos) + ' en total): el equipo pudo suspenderse o el monitor quedarse congelado.') }
    else { Hallazgo 'ok' ('El monitor grabó sin huecos: ' + (Fmt $n) + ' muestras en ' + (Dur $durSeg) + ' (una cada ' + $intervalo + ' s).') }
    if (-not $esAdmin) { Hallazgo 'info' 'Sesión sin permisos de administrador: faltan los FPS (y, en equipos MSI, la corriente y la temperatura reales de la batería), y pueden faltar procesos muy cortos.' }
    if ($sinBateria) { Hallazgo 'info' 'Este equipo no tiene batería (o no la informa): se analizan el consumo, las temperaturas, los juegos y los programas.' }

    foreach ($e in @($evWin | Where-Object { $_.Nivel -eq 'grave' })) { Hallazgo 'grave' ($e.Hora + ' · ' + $e.Texto) }
    if ($segBatMal -gt 0) { Hallazgo 'grave' ('La batería dejó de responder durante ' + (Dur $segBatMal) + '.') }

    if ($hayMsi -and $mahAc -gt 20) {
        $wh = $mahAc * 12.0 / 1000
        $txt = 'Estando enchufada, la batería aportó ' + (Fmt $mahAc 0 ' mAh') + ' (≈ ' + (Fmt $wh 1 ' Wh') + ') en ' + (Dur $segDescAc) + ' en total; el peor momento fue ' + (Fmt $maPeor 0 ' mA') + '.'
        if ($umbral -like '<*') { $txt += ' Se descarga incluso con menos de 40 W de CPU+GPU: el cargador apenas da para el equipo en reposo.' }
        elseif ($umbral -match '(\d+)') { $txt += ' Empieza a descargarse cuando la CPU y la GPU juntas pasan de unos ' + $matches[1] + ' W (tramo ' + $umbral + '): por encima de eso el cargador, o el límite que le pone el equipo, no da abasto.' }
        Hallazgo 'atencion' $txt
    }
    elseif (-not $hayMsi -and $perdidoAc -gt 200) {
        Hallazgo 'atencion' ('Estando enchufada, la batería perdió ' + (Fmt $perdidoAc 0 ' mWh') + ' según Windows: en algunos momentos el cargador no dio abasto.' +
            $(if (-not $esAdmin) { ' En equipos MSI, abriendo el monitor como administrador se ve la corriente real y a partir de qué consumo pasa.' } else { '' }))
    }
    elseif ($hayMsi) { Hallazgo 'ok' 'Con el cargador conectado, la batería no tuvo que aportar energía.' }

    if ($segSinCargar -gt 600) {
        Hallazgo 'atencion' ('Estuvo ' + (Dur $segSinCargar) + ' enchufada sin cargar por debajo del 95 % (llegó a ' + $pctSinCargarMin + ' %). Puede ser el modo de cuidado de la batería del fabricante (MSI Center, Lenovo Vantage, Armoury Crate, MyASUS...) o que el equipo espera a bajar de cierto nivel para volver a cargar.')
    }
    if ($cambiosFcc.Count -gt 0) { Hallazgo 'atencion' ('Windows cambió ' + $cambiosFcc.Count + ' veces la capacidad completa de la batería: el medidor se está recalibrando (suele pasar tras un apagado brusco).') }
    $saludWin = $NaN
    if ($info['Batería'] -match 'diseño (\d+) mWh') { $saludWin = 100.0 * $fccPrev / [double]$matches[1] }
    $saludChip = $NaN
    if ($hayMsi) {
        $ult = $snap[$snap.Count - 1]
        if ($ult.Diseno -gt 0 -and $ult.Fcc -gt 0) { $saludChip = 100.0 * $ult.Fcc / $ult.Diseno }
        $t1 = 'Según el chip de la batería: capacidad completa ' + (Fmt $ult.Fcc 0 ' mAh') + ' de ' + (Fmt $ult.Diseno 0 ' mAh') + ' de diseño (' + (Fmt $saludChip 1 ' %') + ').'
        if (-not [double]::IsNaN($saludWin) -and [math]::Abs($saludWin - $saludChip) -gt 15) { $t1 += ' Windows indica ' + (Fmt $saludWin 1 ' %') + ': ese dato lo calcula el controlador del equipo y se reinicia tras cada apagado brusco, así que el del chip es más fiable.' }
        $nivelSalud = 'info'
        if ($saludChip -lt 60) { $nivelSalud = 'atencion' }
        if ($saludChip -lt 40) { $nivelSalud = 'grave' }
        Hallazgo $nivelSalud $t1
        if (-not [double]::IsNaN($tempMax)) {
            if ($tempMax -gt 50) { Hallazgo 'grave' ('La batería llegó a ' + (Fmt $tempMax 1 ' °C') + ': está demasiado caliente.') }
            elseif ($tempMax -gt 45) { Hallazgo 'atencion' ('La batería llegó a ' + (Fmt $tempMax 1 ' °C') + ': algo caliente.') }
            else { Hallazgo 'ok' ('Temperatura de la batería normal: entre ' + (Fmt $tempMin 1) + ' y ' + (Fmt $tempMax 1 ' °C') + '.') }
        }
    }
    # Voltaje bajo: menos de 3,6 V por celda (las celdas se deducen del voltaje máximo: unos 3,9 V cada una)
    if ($voltMax -gt 0 -and $voltMin -lt [double]::MaxValue) {
        $celdas = [math]::Max(1, [math]::Round($voltMax / 3900))
        if ($voltMin -lt $celdas * 3600) { Hallazgo 'atencion' ('El voltaje de la batería bajó a ' + (Fmt ($voltMin / 1000) 2 ' V') + ': muy bajo para una batería de ' + $celdas + ' celdas.') }
    }
    if ($segBat -gt 60) { Hallazgo 'info' ('Funcionó con batería (sin cargador) durante ' + (Dur $segBat) + '.') }

    $segFreno = 0; $segFuente = 0; $segTermica = 0
    foreach ($k in $razones.Keys) {
        if ($k -like '*fuente*') { $segFuente += $razones[$k] }
        if ($k -like '*freno de hardware*' -or $k -like '*temperatura (hardware)*') { $segFreno += $razones[$k] }
        if ($k -like '*temperatura*') { $segTermica += $razones[$k] }
    }
    if ($segFuente -gt 0) { Hallazgo 'grave' ('La GPU se frenó ' + (Dur $segFuente) + ' por una señal de la fuente de alimentación: el equipo detectó que no le llegaba suficiente energía.') }
    if ($segGT86 -gt 300) { Hallazgo 'atencion' ('La GPU pasó ' + (Dur $segGT86) + ' a 86 °C o más (máximo ' + (Fmt $maxGT 1 ' °C') + ') y se limitó por temperatura ' + (Dur $segTermica) + $(if (-not [double]::IsNaN($gpuFanMax)) { ', con su ventilador al ' + (Fmt $gpuFanMax 0 ' %') } else { '' }) + '. La refrigeración va justa: limpieza del polvo, pasta térmica o limitar los FPS.') }
    if ($segFreno -gt 0) { Hallazgo 'atencion' ('La GPU activó su freno de hardware durante ' + (Dur $segFreno) + ' (temperatura o potencia al límite).') }
    if ($maxMhz -gt $mhzBase * 1.05) { Hallazgo 'info' ('El Turbo del CPU estuvo activo: llegó a ' + (Fmt $maxMhz 0 ' MHz') + '.') }
    elseif ($maxMhz -gt 0) { Hallazgo 'info' ('El Turbo del CPU estuvo desactivado: no pasó de ' + (Fmt $maxMhz 0 ' MHz') + '.') }
    # Una fila por aplicación (la ventana de tiempo alrededor del mínimo puede tener varias lecturas)
    $enRamMin = @($enRamMin | Group-Object Aplicación | ForEach-Object { $_.Group | Sort-Object _Priv -Descending | Select-Object -First 1 })
    if ($ramMinT -ne $null -and $ramMin -lt 300) {
        $quien = (@($enRamMin | Sort-Object _Priv -Descending | Select-Object -First 3 | ForEach-Object { $_.Aplicación + ' (' + $_.'Memoria privada' + ')' })) -join ', '
        Hallazgo 'atencion' ('La memoria RAM libre bajó a ' + (Fmt $ramMin 0 ' MB') + ' a las ' + $ramMinT.ToString('HH:mm:ss') + ' y estuvo por debajo de 500 MB durante ' + (Dur $segRam500) + '.' + $(if ($quien) { ' En ese momento lo que más ocupaba: ' + $quien + '.' } else { '' }))
    }
    foreach ($e in @($evWin | Where-Object { $_.Nivel -eq 'atencion' } | Group-Object Texto)) { Hallazgo 'atencion' ($e.Group[0].Hora + ' · ' + $e.Name + $(if ($e.Count -gt 1) { ' (' + $e.Count + ' veces)' } else { '' })) }
    foreach ($e in @($evWin | Where-Object { $_.Nivel -eq 'info' } | Group-Object Texto)) { Hallazgo 'info' ($e.Name + $(if ($e.Count -gt 1) { ' (' + $e.Count + ' veces)' } else { '' })) }
    if ($fallos.Count -gt 0) { Hallazgo 'atencion' ('Se cerraron por un error ' + $fallos.Count + ' procesos: ' + ((@($fallos | Group-Object Proceso | ForEach-Object { $_.Name + ' (' + $_.Count + ')' })) -join ', ') + '.') }
    # Programas sospechosos o para revisar (ver Evaluar): qué son, de qué marca, dónde están y qué hacer
    foreach ($e in $sospechosos) {
        Hallazgo 'grave' ('Programa sospechoso: ' + (Describir-Programa $e) + '. Por qué: ' + $e.Motivo + '. Ubicación: ' + $e.Ruta +
            '. Qué hacer: analízalo con el antivirus (clic derecho en el archivo > «Analizar con Microsoft Defender») y, si no sabes qué es, no lo vuelvas a abrir.')
    }
    foreach ($e in $aRevisar) {
        $id = Identificar $e.Ruta
        Hallazgo 'atencion' ('Programa a revisar: ' + (Describir-Programa $e) + '. Por qué: ' + $e.Motivo + '. Ubicación: ' + $e.Ruta +
            $(if ($id -ne $null) { '. Pertenece a: ' + (Texto-Programa $id) + '. Si no lo instalaste a propósito: ' + $id.Como } else { '.' }))
    }
    if ($sinFirmaConocidos.Count -gt 0) {
        Hallazgo 'info' ('Sin firma digital, pero pertenecen a programas instalados: ' + ((@($sinFirmaConocidos | ForEach-Object { $_.Nombre } | Select-Object -Unique)) -join ', ') + '. Es habitual en juegos.')
    }
    $deTerceros = @($tablaInstalados | Where-Object { $_.Tipo -ne 'Controlador' })
    if ($deTerceros.Count -gt 0) {
        Hallazgo 'info' ('Además de Windows, se ejecutaron programas de ' + $deTerceros.Count + ' aplicaciones instaladas. En el detalle, «Programas instalados detrás de lo que se ejecutó», tienes la ubicación de cada uno y cómo desinstalarlo.')
    }
    if ($sospechosos.Count -eq 0 -and $aRevisar.Count -eq 0 -and $revision.Count -gt 0) {
        Hallazgo 'ok' ('Ningún programa sospechoso: de los ' + $revision.Count + ' programas que se vieron, ' + $conFirma + ' tienen firma digital válida y el resto son procesos protegidos de Windows o pertenecen a programas instalados. En el detalle, «¿Es de fiar lo que se ejecutó?», está cada uno con su marca y su firma.')
    }
    # Juegos a más de 90 FPS de media (según la columna del juego de sistema.csv)
    $juegosRapidos = @($juegos | Where-Object { $_.NFps -gt 0 } | Group-Object Juego | ForEach-Object {
        $sf = ($_.Group | Measure-Object SumFps -Sum).Sum; $nf = ($_.Group | Measure-Object NFps -Sum).Sum
        if ($sf / $nf -gt 90) { [pscustomobject]@{ Juego = $_.Name; Fps = $sf / $nf } }
    })
    if ($juegosRapidos.Count -gt 0 -and ($mahAc -gt 20 -or $perdidoAc -gt 200 -or $segGT86 -gt 300)) {
        Hallazgo 'info' ('Sugerencia: ' + (($juegosRapidos | ForEach-Object { $_.Juego + ' iba a ' + (Fmt $_.Fps 0) + ' FPS' }) -join ' y ') + '. Limitar los FPS (a 60 o 90) baja el consumo y la temperatura' + $(if ($sinBateria) { '.' } else { ', y así la batería no tiene que ayudar al cargador.' }))
    }

    $orden = @{ grave = 0; atencion = 1; info = 2; ok = 3 }
    $hallazgos = @($hallazgos | Sort-Object { $orden[$_.Nivel] }, I)

    # ================================================================== indicadores

    $nivelBat = ''
    if ($pctFin -lt $pctIni) { $nivelBat = 'atencion' }
    Kpi 'Grabado' (Dur $durSeg) ((Fmt $n) + ' muestras · ' + (Fmt $cobertura 1 ' %') + ' de cobertura') $(if ($huecos.Count -gt 0) { 'atencion' } else { 'ok' })
    if ($sinBateria) { Kpi 'Batería' 'no tiene' 'equipo sin batería' '' }
    else { Kpi 'Batería' ("$pctIni % → $pctFin %") ('mín. ' + $pctMin + ' % · cargando ' + (Dur $segCarga)) $nivelBat }
    if ($sinBateria) { }
    elseif ($hayMsi) {
        Kpi 'Aportó enchufada' (Fmt $mahAc 0 ' mAh') ('≈ ' + (Fmt ($mahAc * 12 / 1000) 1 ' Wh') + ' · peor ' + (Fmt $maPeor 0 ' mA')) $(if ($mahAc -gt 20) { 'atencion' } else { 'ok' })
        Kpi 'Se descarga desde' $(if ($umbral) { $umbral } else { 'no se descargó' }) 'CPU+GPU, media de 10 s' $(if ($umbral) { 'atencion' } else { 'ok' })
        Kpi 'Salud (chip)' (Fmt $saludChip 1 ' %') ('Windows dice ' + (Fmt $saludWin 1 ' %')) ''
        Kpi 'Temp. batería' ((Fmt $tempMin 1) + '–' + (Fmt $tempMax 1 ' °C')) 'según el chip' $(if ($tempMax -gt 45) { 'atencion' } else { 'ok' })
    }
    else {
        Kpi 'Perdida enchufada' (Fmt $perdidoAc 0 ' mWh') 'según Windows (sin datos de MSI)' $(if ($perdidoAc -gt 200) { 'atencion' } else { '' })
    }
    Kpi 'CPU + GPU' ((Fmt ($sumW / [math]::Max(1, $nW)) 0) + ' / ' + (Fmt $maxW 0 ' W')) 'media / máxima' ''
    Kpi 'GPU' (Fmt (Pos $maxGT) 0 ' °C') $(if ($maxGT -gt 0) { (Dur $segGT86) + ' a ≥ 86 °C' } else { 'sin temperatura (solo GPU NVIDIA)' }) $(if ($segGT86 -gt 300) { 'atencion' } else { '' })
    Kpi 'RAM libre mínima' (Fmt $ramMin 0 ' MB') ('memoria comprometida máx. ' + (Fmt $comMax 0 ' %')) $(if ($ramMin -lt 300) { 'atencion' } else { '' })

    # ================================================================== resumen (HTML)

    $sbR = New-Object System.Text.StringBuilder
    [void]$sbR.Append('<div class="kpis">')
    foreach ($k in $kpis) { [void]$sbR.Append('<div class="kpi ' + $k.Nivel + '"><div class="e">' + (Hx $k.Etiqueta) + '</div><div class="v">' + (Hx $k.Valor) + '</div><div class="nota">' + (Hx $k.Nota) + '</div></div>') }
    [void]$sbR.Append('</div><h3>Lo que encontró</h3>' + (Html-Hallazgos $hallazgos))

    $consumoTxt = 'sin datos'
    if ($consumos.Count -gt 0) { $consumoTxt = 'CPU ' + (Fmt (($consumos | Measure-Object -Average).Average) 2 ' %') + ' de media (máx. ' + (Fmt (($consumos | Measure-Object -Maximum).Maximum) 2 ' %') + '), RAM hasta ' + (Fmt $ramMonitor 0 ' MB') }
    $estado = @(
        [pscustomobject]@{ Dato = 'Inicio'; Valor = $t0.ToString('dddd dd/MM/yyyy HH:mm:ss', $es) },
        [pscustomobject]@{ Dato = 'Última muestra'; Valor = $tUlt.ToString('dddd dd/MM/yyyy HH:mm:ss', $es) },
        [pscustomobject]@{ Dato = 'Duración'; Valor = (Dur $durSeg) },
        [pscustomobject]@{ Dato = 'Muestras'; Valor = ((Fmt $n) + ' de ' + (Fmt $esperadas) + ' esperadas (' + (Fmt $cobertura 1 ' %') + '), ' + $huecos.Count + ' huecos') },
        [pscustomobject]@{ Dato = 'Cómo terminó'; Valor = $cierre },
        [pscustomobject]@{ Dato = 'Permisos'; Valor = $(if ($esAdmin) { 'Administrador' } else { 'Usuario normal' }) },
        [pscustomobject]@{ Dato = 'FPS'; Valor = $(if ($estadoFps) { $estadoFps } elseif ($esAdmin) { 'sin datos' } else { 'requiere administrador' }) },
        [pscustomobject]@{ Dato = 'Procesos'; Valor = $(if ($estadoProcesos) { $estadoProcesos } else { 'revisados cada ' + $intervalo + ' s' }) },
        [pscustomobject]@{ Dato = 'Datos de MSI'; Valor = $(if ($hayMsi) { $crudo.Count.ToString() + ' valores de ' + (@($crudo.Keys | ForEach-Object { ($_ -split '\|')[0] } | Select-Object -Unique)).Count + ' clases' } elseif ($esAdmin) { 'sin datos' } else { 'requiere administrador' }) },
        [pscustomobject]@{ Dato = 'Consumo del monitor'; Valor = $consumoTxt }
    )
    [void]$sbR.Append('<div class="dos"><div><h3>Estado del monitor</h3>' + (Html-Tabla $estado @('Dato', 'Valor')) + '</div>')

    $tablaJuegos = @(foreach ($jj in $juegos) {
        $fpsTxt = 'n/d'
        if ($jj.NFps -gt 0) { $fpsTxt = Fmt ($jj.SumFps / $jj.NFps) 0 }
        [pscustomobject]@{ Juego = $jj.Juego; Desde = $jj.Desde.ToString('HH:mm'); Hasta = $jj.Hasta.ToString('HH:mm'); Duración = (Dur ($jj.Hasta - $jj.Desde).TotalSeconds); 'FPS medio' = $fpsTxt; 'CPU+GPU medio' = (Fmt ($jj.SumW / [math]::Max(1, $jj.NW)) 0 ' W'); 'GPU máx.' = (Fmt (Pos $jj.MaxGT) 0 ' °C') }
    })
    [void]$sbR.Append('<div><h3>Juegos</h3>' + (Html-Tabla $tablaJuegos @('Juego', 'Desde', 'Hasta', 'Duración', 'FPS medio', 'CPU+GPU medio', 'GPU máx.') @('FPS medio', 'CPU+GPU medio', 'GPU máx.')) + '</div></div>')
    $notaFiable = '<p class="tenue">«Qué es» y «Marca» salen del propio archivo; la firma digital la comprueba Windows. «Fiable» = firma válida de quien lo hizo.</p>'
    [void]$sbR.Append('<h3>Aplicaciones abiertas</h3>' + $notaFiable + (Html-Tabla @($tablaApps | Select-Object -First 10) @('Aplicación', 'Qué es', 'Marca', 'Firma digital', '¿Fiable?', 'Tiempo abierta', 'CPU media', 'Memoria máx.', 'Ubicación') @('CPU media', 'Memoria máx.')))
    [void]$sbR.Append('<h3>En segundo plano (los que más CPU usaron)</h3>' + (Html-Tabla @($tablaFondo | Select-Object -First 10) @('Proceso', 'Qué es', 'Marca', 'Firma digital', '¿Fiable?', 'CPU media', 'CPU máxima', 'Memoria máx.', 'Ubicación') @('CPU media', 'CPU máxima', 'Memoria máx.')))
    $alerta = @($tablaRevision | Where-Object { $_.'¿Fiable?' -eq 'SOSPECHOSO' -or $_.'¿Fiable?' -eq 'Revisar' -or $_.'¿Fiable?' -eq 'No deseado' })
    if ($alerta.Count -gt 0) {
        [void]$sbR.Append('<h3>Programas sospechosos o para revisar</h3>' + (Html-Tabla $alerta @('Programa', '¿Fiable?', 'Qué es', 'Marca', 'Firma digital', 'Por qué', 'Ubicación')))
    }

    # ================================================================== detalle (HTML)

    Seccion 'Cronología' (Html-Tabla $crono @('Hora', 'Tipo', 'Detalle'))

    $tablaVent = @(foreach ($vk in $ventanas.Keys) {
        $v = $ventanas[$vk]
        $jv = ''
        if ($v.Juegos.Count -gt 0) { $jv = ($v.Juegos.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 1).Key }
        $cambio = $v.CapFin - $v.CapIni
        [pscustomobject]@{ Desde = $v.Inicio.ToString('dd/MM HH:mm'); Juego = $jv; 'Cambio de batería' = ((Fmt $cambio 0) + ' mWh'); 'Corriente media' = $(if ($v.NMa -gt 0) { Fmt ($v.SumMa / $v.NMa) 0 ' mA' } else { 'n/d' }); 'CPU+GPU medio' = (Fmt ($v.SumW / [math]::Max(1, $v.NW)) 0 ' W'); 'CPU+GPU máx.' = (Fmt $v.MaxW 0 ' W'); 'GPU máx.' = (Fmt (Pos $v.MaxGT) 0 ' °C'); 'FPS medio' = $(if ($v.NFps -gt 0) { Fmt ($v.SumFps / $v.NFps) 0 } else { '' }) }
    })
    $htmlBat = ''
    if ($sinBateria) { $htmlBat = '<p>Este equipo no tiene batería (o no la informa a Windows): aquí solo cuenta el consumo de cada tramo.</p>' }
    else { $htmlBat = '<p>Batería según Windows: ' + "$pctIni % → $pctFin %" + ' (' + (Fmt $capIni 0) + ' → ' + (Fmt $capFin 0 ' mWh') + '), capacidad completa ' + (Fmt $fccPrev 0 ' mWh') + '. Cargando: ' + (Dur $segCarga) + '. Con cargador: ' + (Dur $segAc) + '; sin cargador: ' + (Dur $segBat) + '. Perdido estando enchufada: ' + (Fmt $perdidoAc 0 ' mWh') + '; cargado: ' + (Fmt $ganado 0 ' mWh') + '. Voltaje: ' + (Fmt ($voltMin / 1000) 2) + '–' + (Fmt ($voltMax / 1000) 2 ' V') + '.</p>' }
    $htmlBat += '<h4>Cada 20 minutos</h4>' + (Html-Tabla $tablaVent @('Desde', 'Juego', 'Cambio de batería', 'Corriente media', 'CPU+GPU medio', 'CPU+GPU máx.', 'GPU máx.', 'FPS medio') @('Cambio de batería', 'Corriente media', 'CPU+GPU medio', 'CPU+GPU máx.', 'GPU máx.', 'FPS medio'))
    if ($hayMsi) {
        $tablaBandas = @(foreach ($nb in $bandas.Keys) {
            $bd = $bandas[$nb]
            if ($bd.N -eq 0) { continue }
            [pscustomobject]@{ 'CPU+GPU (10 s)' = $nb; Muestras = $bd.N; 'Corriente media' = (Fmt ($bd.SumMa / $bd.N) 0 ' mA'); 'Peor' = (Fmt $bd.MinMa 0 ' mA'); 'Tiempo descargando' = (Fmt (100.0 * $bd.NDesc / $bd.N) 0 ' %'); 'Aporte aprox.' = (Fmt (-12.0 * $bd.SumMa / $bd.N / 1000) 2 ' W') }
        })
        $htmlBat += '<h4>Corriente real de la batería según el consumo (solo con cargador)</h4><p class="tenue">Corriente negativa: la batería ayuda al cargador. Cada fila agrupa las lecturas de MSI (cada ~10 s) según la media de CPU+GPU de los 10 segundos anteriores.</p>' + (Html-Tabla $tablaBandas @('CPU+GPU (10 s)', 'Muestras', 'Corriente media', 'Peor', 'Tiempo descargando', 'Aporte aprox.') @('Muestras', 'Corriente media', 'Peor', 'Tiempo descargando', 'Aporte aprox.'))
        $ult = $snap[$snap.Count - 1]; $pri = $snap[0]
        $htmlBat += '<p>Según el chip de la batería: carga ' + (Fmt $pri.Pct 0) + ' % → ' + (Fmt $ult.Pct 0 ' %') + ', restante ' + (Fmt $pri.Rem 0) + ' → ' + (Fmt $ult.Rem 0 ' mAh') + ', capacidad completa ' + (Fmt $ult.Fcc 0 ' mAh') + ' de ' + (Fmt $ult.Diseno 0 ' mAh') + '. Salió de la batería: ' + (Fmt $mahAc 0 ' mAh') + ' con cargador y ' + (Fmt $mahBat 0 ' mAh') + ' sin él; entró al cargar: ' + (Fmt $mahCarga 0 ' mAh') + '.</p>'
    }
    if ($cambiosFcc.Count -gt 0) { $htmlBat += '<h4>Cambios de la capacidad completa según Windows</h4><ul>' + (($cambiosFcc | ForEach-Object { '<li>' + (Hx $_) + '</li>' }) -join '') + '</ul>' }
    if ($huecos.Count -gt 0) { $htmlBat += '<h4>Huecos sin muestras</h4>' + (Html-Tabla $huecos @('Desde', 'Hasta', 'Duración')) }
    Seccion 'Batería y cargador' $htmlBat

    $tablaRaz = @(foreach ($k in $razones.Keys) { [pscustomobject]@{ Motivo = $k; Tiempo = (Dur $razones[$k]); _S = $razones[$k] } }) | Sort-Object _S -Descending
    $htmlTemp = '<p>GPU: máximo ' + (Fmt (Pos $maxGT) 1 ' °C') + ', ' + (Dur $segGT86) + ' a 86 °C o más. Zona térmica ACPI: máximo ' + (Fmt (Pos $maxAcpi) 1 ' °C') + '. CPU: hasta ' + (Fmt (Pos $maxMhz) 0 ' MHz') + ' y ' + (Fmt (Pos $maxCpuW) 1 ' W') + '.'
    if ($hayMsi) { $htmlTemp += ' Según el controlador del equipo: CPU hasta ' + (Fmt $cpuCMax 0 ' °C') + ' (ventilador hasta ' + (Fmt $cpuFanMax 0 ' %') + '), GPU hasta ' + (Fmt $gpuCMax 0 ' °C') + ' (ventilador hasta ' + (Fmt $gpuFanMax 0 ' %') + ').' }
    $htmlTemp += '</p><h4>Por qué se limitó la GPU</h4>' + (Html-Tabla $tablaRaz @('Motivo', 'Tiempo') @('Tiempo'))
    Seccion 'Temperaturas y limitaciones' $htmlTemp

    Seccion 'FPS' ('<p class="tenue">Cada proceso que dibuja en pantalla. Que Chrome o Discord dibujen mientras juegas le quita GPU al juego.</p>' + (Html-Tabla $tablaFps @('Proceso', 'Tiempo dibujando', 'FPS medio', 'FPS en el 5 % peor', 'Segundos con tirones (>50 ms)', 'Peor cuadro') @('FPS medio', 'FPS en el 5 % peor', 'Segundos con tirones (>50 ms)', 'Peor cuadro')))

    $htmlMem = '<p>RAM libre mínima: ' + (Fmt $ramMin 0 ' MB') + $(if ($ramMinT -ne $null) { ' a las ' + $ramMinT.ToString('HH:mm:ss') } else { '' }) + '; por debajo de 500 MB durante ' + (Dur $segRam500) + '. Memoria comprometida máxima: ' + (Fmt $comMax 1 ' %') + '. Memoria privada de todos los procesos: hasta ' + (Fmt $maxTotPriv 0 ' MB') + '.</p>'
    if ($enRamMin.Count -gt 0) { $htmlMem += '<h4>Lo que más memoria ocupaba en ese momento</h4>' + (Html-Tabla @($enRamMin | Sort-Object _Priv -Descending | Select-Object -First 10) @('Aplicación', 'Instancias', 'Memoria privada', 'En RAM') @('Instancias', 'Memoria privada', 'En RAM')) }
    Seccion 'Memoria' $htmlMem

    Seccion ('¿Es de fiar lo que se ejecutó? (' + $revision.Count + ' programas: ' + $sospechosos.Count + ' sospechosos, ' + $aRevisar.Count + ' para revisar)') (
        '<p class="tenue">Todo lo que se vio funcionar durante la sesión, lo más preocupante primero. «Fiable»: lleva la firma digital válida de quien lo hizo. ' +
        '«Probablemente fiable»: proceso protegido de Windows, app de la Store o programa instalado sin firma (habitual en juegos). ' +
        '«Revisar»: sin firma y sin un programa instalado detrás. «SOSPECHOSO»: imita un proceso de Windows, tiene la firma rota o no tiene firma y se ejecutó desde una carpeta temporal o de descargas. ' +
        'Ante la duda, analízalo con el antivirus (clic derecho en el archivo > «Analizar con Microsoft Defender»).</p>' +
        (Html-Tabla $tablaRevision @('Programa', '¿Fiable?', 'Qué es', 'Marca', 'Firma digital', 'Por qué', 'Ubicación')))

    Seccion 'Programas instalados detrás de lo que se ejecutó' ('<p class="tenue">A qué programa pertenece cada ejecutable que se vio funcionar (sin contar los de Windows) y cómo desinstalarlo. «Probable» quiere decir que se dedujo por la carpeta del fabricante. Antes de desinstalar algo, asegúrate de que no lo necesitas.</p>' +
        (Html-Tabla $tablaInstalados @('Programa instalado', 'Versión', 'Tipo', 'Ejecutables', 'Carpeta', 'Cómo quitarlo', 'Comando de desinstalación')))

    $htmlProc = '<h4>Aplicaciones (todas las vigiladas)</h4>' + (Html-Tabla $tablaApps @('Aplicación', 'Qué es', 'Marca', 'Firma digital', '¿Fiable?', 'Tiempo abierta', 'CPU media', 'CPU máxima', 'Memoria máx.', 'Procesos', 'Ubicación', 'Programa instalado') @('CPU media', 'CPU máxima', 'Memoria máx.', 'Procesos'))
    $htmlProc += '<h4>Procesos en segundo plano que usaron CPU</h4><p class="tenue">Solo se registran los que estaban entre los que más CPU usaban en cada momento.</p>' + (Html-Tabla $tablaFondo @('Proceso', 'Qué es', 'Marca', 'Firma digital', '¿Fiable?', 'Veces entre los que más CPU usaban', 'CPU media', 'CPU máxima', 'Memoria máx.', 'Ubicación', 'Programa instalado') @('Veces entre los que más CPU usaban', 'CPU media', 'CPU máxima', 'Memoria máx.'))
    $htmlProc += '<h4>Programas que se abrieron (' + $totalInicios + ', ' + $totalFugaces + ' duraron menos de 2 s)</h4>' + (Html-Tabla $tablaLanz @('Programa', 'Qué es', 'Marca', 'Firma digital', '¿Fiable?', 'Veces', 'Duraron < 2 s', 'Lo abrió', 'Ubicación', 'Programa instalado', 'Cómo quitarlo') @('Veces', 'Duraron < 2 s'))
    if ($fallos.Count -gt 0) { $htmlProc += '<h4>Procesos que se cerraron por un error</h4>' + (Html-Tabla $fallos @('Hora', 'Proceso', 'Código', 'Significado', 'Ubicación')) }
    if ($antiguo) { $htmlProc += '<p class="tenue">Sesión de una versión anterior del monitor: solo hay inicios de procesos, sin cierres.</p>' }
    Seccion 'Aplicaciones y procesos en segundo plano' $htmlProc

    Seccion 'Eventos de Windows' ('<p class="tenue">Apagados bruscos, errores de hardware, bloqueos de la GPU, programas que fallaron y límites del firmware durante la sesión (y en el arranque siguiente).</p>' + (Html-Tabla $evWin @('Hora', 'Origen', 'Id', 'Texto')))

    $colsFinal = @('fecha_hora', 'cargador', 'cargando', 'bateria_pct_windows', 'capacidad_mwh', 'voltaje_mv', 'cpu_mas_gpu_w', 'gpu_temp_c', 'gpu_razones', 'ram_libre_mb', 'juego', 'juego_fps')
    $finFilas = @(foreach ($f in $cola) {
        $o = [ordered]@{}
        foreach ($nc in $colsFinal) { if ($c.ContainsKey($nc)) { $o[$nc] = $f[$c[$nc]] } }
        [pscustomobject]$o
    })
    $titFinal = 'Últimos 30 segundos grabados'
    if ($abrupto) { $titFinal = 'Últimos 30 segundos antes del apagado brusco' }
    Seccion $titFinal (Html-Tabla $finFilas @($colsFinal | Where-Object { $c.ContainsKey($_) }))

    if ($crudo.Count -gt 0) {
        $tablaCrudo = @(foreach ($k in $crudo.Keys) {
            $cr = $crudo[$k]
            $partes = $k -split '\|'
            [pscustomobject]@{ Clase = $partes[0]; Índice = $partes[1]; Significado = [string]$significado[$k]; Primero = $cr.Primero; Mínimo = (Fmt $cr.Min 0); Máximo = (Fmt $cr.Max 0); Último = $cr.Ultimo; Cambios = $cr.Cambios }
        })
        Seccion 'Datos de MSI (todos los valores)' ('<p class="tenue">MSI no documenta estos valores: el significado está deducido comparándolos con los datos de Windows.</p>' + (Html-Tabla $tablaCrudo @('Clase', 'Índice', 'Significado', 'Primero', 'Mínimo', 'Máximo', 'Último', 'Cambios') @('Mínimo', 'Máximo', 'Cambios')))
    }

    # Tiempo con cada juego. Una sesión puede tener varios tramos del mismo juego, y con dos juegos
    # abiertos a la vez la columna dice "A + B": cuenta para los dos.
    $porJuego = @{}
    foreach ($jj in $juegos) {
        $segJ = ($jj.Hasta - $jj.Desde).TotalSeconds + $intervalo
        foreach ($nombreJ in ($jj.Juego -split ' \+ ')) { if ($nombreJ) { $porJuego[$nombreJ] = [double]$porJuego[$nombreJ] + $segJ } }
    }
    $tiempoJuegos = @($porJuego.GetEnumerator() | Sort-Object Value -Descending | ForEach-Object { [pscustomobject]@{ Nombre = $_.Key; Seg = [double]$_.Value } })
    # Salud de la batería: la del chip (equipos MSI con administrador) es más fiable que la de Windows
    $salud = $saludChip; $saludFuente = 'chip'
    if ([double]::IsNaN($salud)) { $salud = $saludWin; $saludFuente = 'windows' }

    return [pscustomobject]@{
        Nombre = $ses.Nombre; Inicio = $t0; Fin = $tUlt; Duracion = $durSeg; Cierre = $cierre; NivelCierre = $nivelCierre; Abrupto = $abrupto
        Hallazgos = $hallazgos; Kpis = $kpis; Resumen = $sbR.ToString(); Detalle = $detalle.ToString()
        PctIni = $pctIni; PctFin = $pctFin; Juegos = $tiempoJuegos; SinBateria = $sinBateria; Salud = $salud; SaludFuente = $saludFuente
        Sospechosos = @($sospechosos | ForEach-Object { $_.Nombre } | Select-Object -Unique); ARevisar = @($aRevisar | ForEach-Object { $_.Nombre } | Select-Object -Unique)
    }
}
# ------------------------------------------------------------------ páginas HTML

$css = @'
:root { color-scheme: light dark; --fondo:#f6f6f3; --tarjeta:#ffffff; --texto:#1d2025; --tenue:#62666d; --linea:#e2e2dc;
  --ok:#166534; --ok-f:#dcfce7; --at:#92400e; --at-f:#fef3c7; --gr:#991b1b; --gr-f:#fee2e2; --in:#1e40af; --in-f:#dbeafe; }
@media (prefers-color-scheme: dark) { :root { --fondo:#15171b; --tarjeta:#1e2127; --texto:#e7e7e4; --tenue:#a2a6ad; --linea:#30343b;
  --ok:#86efac; --ok-f:#173322; --at:#fcd34d; --at-f:#3a2d0e; --gr:#fca5a5; --gr-f:#3d1818; --in:#93c5fd; --in-f:#172a47; } }
* { box-sizing: border-box; }
body { margin: 0; background: var(--fondo); color: var(--texto); font: 15px/1.5 "Segoe UI", system-ui, sans-serif; }
main { max-width: 1180px; margin: 0 auto; padding: 24px 16px 48px; }
a { color: var(--in); }
h1 { font-size: 26px; margin: 0 0 4px; } h2 { font-size: 20px; margin: 0 0 4px; } h3 { font-size: 16px; margin: 20px 0 8px; } h4 { font-size: 15px; margin: 18px 0 6px; }
.tenue { color: var(--tenue); }
.tarjeta { background: var(--tarjeta); border: 1px solid var(--linea); border-radius: 12px; padding: 18px 20px; margin: 18px 0; }
.cabecera { display: flex; flex-wrap: wrap; gap: 8px 16px; align-items: baseline; justify-content: space-between; }
.kpis { display: grid; grid-template-columns: repeat(auto-fill, minmax(170px, 1fr)); gap: 10px; margin-top: 14px; }
.kpi { border: 1px solid var(--linea); border-radius: 10px; padding: 10px 12px; }
.kpi .e { color: var(--tenue); font-size: 13px; } .kpi .v { font-size: 21px; font-weight: 600; font-variant-numeric: tabular-nums; } .kpi .nota { color: var(--tenue); font-size: 12.5px; }
.kpi.atencion { border-color: var(--at); } .kpi.grave { border-color: var(--gr); } .kpi.ok .v { color: var(--ok); } .kpi.atencion .v { color: var(--at); } .kpi.grave .v { color: var(--gr); }
ul.hallazgos { list-style: none; padding: 0; margin: 0; }
ul.hallazgos li { padding: 8px 12px; border-radius: 8px; margin: 6px 0; }
li.grave { background: var(--gr-f); } li.atencion { background: var(--at-f); } li.info { background: var(--in-f); } li.ok { background: var(--ok-f); }
.chip { display: inline-block; font-size: 12px; font-weight: 700; text-transform: uppercase; letter-spacing: .03em; margin-right: 8px; min-width: 64px; }
li.grave .chip { color: var(--gr); } li.atencion .chip { color: var(--at); } li.info .chip { color: var(--in); } li.ok .chip { color: var(--ok); }
.estado { font-weight: 600; padding: 3px 10px; border-radius: 999px; font-size: 13px; white-space: nowrap; }
.estado.ok { background: var(--ok-f); color: var(--ok); } .estado.atencion { background: var(--at-f); color: var(--at); } .estado.grave { background: var(--gr-f); color: var(--gr); } .estado.info { background: var(--in-f); color: var(--in); }
.dos { display: grid; grid-template-columns: repeat(auto-fit, minmax(420px, 1fr)); gap: 0 24px; }
.desliza { overflow-x: auto; }
table { border-collapse: collapse; width: 100%; font-size: 13.5px; }
th, td { text-align: left; padding: 6px 8px; border-bottom: 1px solid var(--linea); vertical-align: top; }
th { color: var(--tenue); font-weight: 600; white-space: nowrap; } td.n { text-align: right; font-variant-numeric: tabular-nums; white-space: nowrap; }
td:not(.n) { min-width: 110px; max-width: 420px; overflow-wrap: anywhere; }
details { border-top: 1px solid var(--linea); } details:first-of-type { border-top: none; }
summary { cursor: pointer; font-weight: 600; padding: 10px 0; }
.cuerpo { padding-bottom: 12px; }
.boton { display: inline-block; padding: 7px 14px; border-radius: 8px; background: var(--in-f); color: var(--in); font-weight: 600; text-decoration: none; }
.boton:hover { text-decoration: underline; }
td.v-grave { color: var(--gr); font-weight: 700; } td.v-atencion { color: var(--at); font-weight: 600; } td.v-ok { color: var(--ok); }

/* Filtros: botones de radio escondidos y sus etiquetas como botones. Sin JavaScript. */
input.f { position: absolute; opacity: 0; width: 1px; height: 1px; margin: 0; pointer-events: none; }
.filtros { display: grid; gap: 10px; }
.grupo { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }
.grupo > span { color: var(--tenue); font-size: 13px; min-width: 64px; }
.filtros label { cursor: pointer; border: 1px solid var(--linea); background: var(--tarjeta); border-radius: 999px; padding: 5px 12px; font-size: 14px; user-select: none; }
.filtros label:hover { border-color: var(--tenue); }
.filtros label b { font-weight: 600; color: var(--tenue); margin-left: 4px; }

/* Una tarjeta por sesión; las ocultas por el filtro no cuentan en «Mostrando N» */
.lista { display: flex; flex-direction: column; gap: 10px; counter-reset: visibles; }
.lista > .ses { background: var(--tarjeta); border: 1px solid var(--linea); border-radius: 12px; counter-increment: visibles; }
.lista > .ses > summary { list-style: none; display: flex; flex-wrap: wrap; gap: 4px 16px; align-items: center; padding: 12px 16px; font-weight: 400; }
.lista > .ses > summary::-webkit-details-marker { display: none; }
.lista > .ses > summary::before { content: '\25B8'; color: var(--tenue); }
.lista > .ses[open] > summary::before { content: '\25BE'; }
.ses .fecha { font-weight: 600; flex: 1 1 280px; }
.ses .dato { color: var(--tenue); font-size: 14px; }
.lista > .ses > .cuerpo { padding: 4px 16px 16px; border-top: 1px solid var(--linea); }
.cuenta { order: -1; margin: 0; color: var(--tenue); font-size: 14px; }
.vacio { display: none; margin: 0; padding: 18px 20px; border: 1px dashed var(--linea); border-radius: 12px; color: var(--tenue); }
@media (max-width: 560px) { .dos { grid-template-columns: 1fr; } .kpis { grid-template-columns: repeat(2, 1fr); } .ses .fecha { flex-basis: 100%; } }
'@

function Cabecera-Html([string]$titulo, [string]$estiloExtra) {
    return '<!doctype html><html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>' +
        (Hx $titulo) + '</title><style>' + $css + $estiloExtra + '</style></head><body>'
}

function Mayuscula([string]$s) { if ($s.Length -gt 0) { return $s.Substring(0, 1).ToUpper($es) + $s.Substring(1) } return $s }

# "Lunes 18 de noviembre, 20:13 a 23:45" (o "... al martes 19 de noviembre, 01:05")
function Rango([datetime]$a, [datetime]$b) {
    $f = 'dddd d ''de'' MMMM, HH:mm'
    $t = Mayuscula $a.ToString($f, $es)
    if ($b.Date -eq $a.Date) { return $t + ' a ' + $b.ToString('HH:mm', $inv) }
    return $t + ' al ' + $b.ToString($f, $es)
}

function Fecha([string]$s) { return [datetime]::ParseExact($s, 'yyyy-MM-ddTHH:mm:ss', $inv) }

# Página con todo el detalle de una sesión: informes\sesiones\<sesión>.html
function Pagina-Sesion($a) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append((Cabecera-Html ('Sesión del ' + $a.Inicio.ToString('dd/MM/yyyy HH:mm', $inv)) ''))
    [void]$sb.Append('<main><p><a href="../informe.html">&larr; Todas las sesiones</a></p>')
    [void]$sb.Append('<div class="tarjeta"><div class="cabecera"><h1>' + (Hx (Rango $a.Inicio $a.Fin)) + '</h1><span class="estado ' + $a.NivelCierre + '">' + (Hx $a.Cierre) + '</span></div>')
    [void]$sb.Append('<p class="tenue">' + (Hx (Dur $a.Duracion)) + ' grabadas · carpeta ' + (Hx $a.Nombre) + '</p>' + $a.Resumen)
    if ($a.Detalle) { [void]$sb.Append('<h3>Detalle</h3><p class="tenue">Haz clic en cada apartado para desplegarlo.</p>' + $a.Detalle) }
    [void]$sb.Append('</div><p class="tenue">Analizada el ' + (Hx (Get-Date).ToString('dd/MM/yyyy HH:mm', $inv)) + ' por analizar.ps1.</p></main></body></html>')
    return $sb.ToString()
}

# ------------------------------------------------------------------ análisis guardado de cada sesión

# Cambia si cambia cualquier archivo de la sesión o si deja de estar en curso: entonces se vuelve a analizar
function Firma-Sesion($s) {
    $partes = @(Get-ChildItem -LiteralPath $s.Ruta -File | Sort-Object Name | ForEach-Object { $_.Name + ':' + $_.Length + ':' + $_.LastWriteTimeUtc.Ticks })
    return ($partes -join '|') + '|en curso:' + $s.EnCurso
}

function Num-Json($v) {
    if ($v -eq $null) { return $null }
    $d = [double]$v
    if ([double]::IsNaN($d) -or [double]::IsInfinity($d)) { return $null }
    return $d
}

# Lo que la página principal necesita de cada sesión; es lo que se guarda en sesiones\<sesión>.json
function Para-Indice($a, $s, [string]$firma) {
    return [pscustomobject]@{
        Version = $VersionAnalisis; Firma = $firma; Nombre = $s.Nombre; EnCurso = [bool]$s.EnCurso
        Inicio = ([datetime]$a.Inicio).ToString('yyyy-MM-ddTHH:mm:ss', $inv); Fin = ([datetime]$a.Fin).ToString('yyyy-MM-ddTHH:mm:ss', $inv)
        Duracion = [double]$a.Duracion; Cierre = [string]$a.Cierre; NivelCierre = [string]$a.NivelCierre; Abrupto = [bool]$a.Abrupto
        PctIni = [int]$a.PctIni; PctFin = [int]$a.PctFin; SinBateria = [bool]$a.SinBateria; Salud = (Num-Json $a.Salud); SaludFuente = [string]$a.SaludFuente
        Juegos = @(@($a.Juegos) | Where-Object { $_ } | ForEach-Object { [pscustomobject]@{ Nombre = [string]$_.Nombre; Seg = [double]$_.Seg } })
        Hallazgos = @(@($a.Hallazgos) | Where-Object { $_ } | ForEach-Object { [pscustomobject]@{ Nivel = [string]$_.Nivel; Texto = [string]$_.Texto } })
        Sospechosos = @(@($a.Sospechosos) | Where-Object { $_ } | ForEach-Object { [string]$_ }); ARevisar = @(@($a.ARevisar) | Where-Object { $_ } | ForEach-Object { [string]$_ })
        Resumen = [string]$a.Resumen; Error = ''
    }
}

# ------------------------------------------------------------------ informe

try {
    # Windows PowerShell 5.1 convierte mal a JSON las listas (como {"value":[...],"Count":n}) si no se quita esto
    Remove-TypeData System.Array -ErrorAction SilentlyContinue
    if (-not (Test-Path -LiteralPath $Registros)) {
        throw ('Todavía no hay nada grabado en ' + $Registros + '. Abre el monitor (MonitorBateria.exe), déjalo grabando un rato y vuelve a pedir el informe.')
    }
    $dirInformes = Join-Path (Split-Path $Registros -Parent) 'informes'
    $dirSesiones = Join-Path $dirInformes 'sesiones'
    [void](New-Item -ItemType Directory -Force -Path $dirSesiones)

    $activa = ''
    $rutaActiva = Join-Path $Registros 'sesion_activa.txt'
    if (Test-Path -LiteralPath $rutaActiva) { $activa = ([IO.File]::ReadAllText($rutaActiva)).Trim() }
    $monitorAbierto = @(Get-Process -Name MonitorBateria -ErrorAction SilentlyContinue).Count -gt 0
    $todasSes = @(Get-ChildItem -LiteralPath $Registros -Directory | Where-Object { $_.Name -match '^\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2}$' } | Sort-Object Name | ForEach-Object {
        $sis = Join-Path $_.FullName 'sistema.csv'
        $fin = $_.LastWriteTime
        if (Test-Path -LiteralPath $sis) { $fin = (Get-Item -LiteralPath $sis).LastWriteTime }
        [pscustomobject]@{ Nombre = $_.Name; Ruta = $_.FullName; Inicio = [datetime]::ParseExact($_.Name, 'yyyy-MM-dd_HH-mm-ss', $inv); Fin = $fin; EnCurso = ($_.Name -eq $activa -and $monitorAbierto) }
    })

    Write-Host ''
    Write-Host ('  Sesiones grabadas: {0}' -f $todasSes.Count)
    Write-Host '  Las ya analizadas otras veces van rápido; las nuevas tardan unos segundos cada una.'
    Write-Host ''
    $utf8 = New-Object Text.UTF8Encoding $true
    $resultados = New-Object System.Collections.Generic.List[object]
    $i = 0
    foreach ($s in $todasSes) {
        $i++
        $rutaJson = Join-Path $dirSesiones ($s.Nombre + '.json')
        $rutaHtml = Join-Path $dirSesiones ($s.Nombre + '.html')
        $res = $null
        try {
            $firma = Firma-Sesion $s
            if (-not $Rehacer -and (Test-Path -LiteralPath $rutaJson) -and (Test-Path -LiteralPath $rutaHtml)) {
                try {
                    $guardado = ConvertFrom-Json ([IO.File]::ReadAllText($rutaJson, [Text.Encoding]::UTF8))
                    if ($guardado.Version -eq $VersionAnalisis -and $guardado.Firma -eq $firma) { $res = $guardado }
                }
                catch { }   # guardado dañado: se vuelve a analizar
            }
            if ($res -ne $null) { Write-Host ('  [{0}/{1}] {2}: ya analizada' -f $i, $todasSes.Count, $s.Nombre) -ForegroundColor DarkGray }
            else {
                Write-Host ('  [{0}/{1}] {2}: analizando...' -f $i, $todasSes.Count, $s.Nombre)
                $a = Analizar-Sesion $s
                [IO.File]::WriteAllText($rutaHtml, (Pagina-Sesion $a), $utf8)
                $json = (Para-Indice $a $s $firma) | ConvertTo-Json -Depth 5 -Compress
                [IO.File]::WriteAllText($rutaJson, $json, $utf8)
                $res = ConvertFrom-Json $json   # igual que si viniera de lo guardado
            }
        }
        catch {
            Write-Host ('      No se pudo analizar: {0}' -f $_.Exception.Message) -ForegroundColor Yellow
            $res = [pscustomobject]@{
                Nombre = $s.Nombre; EnCurso = [bool]$s.EnCurso; Inicio = $s.Inicio.ToString('yyyy-MM-ddTHH:mm:ss', $inv); Fin = $s.Inicio.ToString('yyyy-MM-ddTHH:mm:ss', $inv)
                Duracion = 0; Cierre = ''; NivelCierre = 'grave'; Abrupto = $false; PctIni = -1; PctFin = -1; SinBateria = $false; Salud = $null
                Juegos = @(); Hallazgos = @(); Resumen = ''; Error = $_.Exception.Message
            }
        }
        $resultados.Add($res)
    }

    # Lo guardado de sesiones que ya no existen (carpetas borradas) sobra
    $nombres = @{}
    foreach ($s in $todasSes) { $nombres[$s.Nombre] = 1 }
    foreach ($f in @(Get-ChildItem -LiteralPath $dirSesiones -File)) {
        if (-not $nombres.ContainsKey([IO.Path]::GetFileNameWithoutExtension($f.Name))) { Remove-Item -LiteralPath $f.FullName -Force -ErrorAction SilentlyContinue }
    }

    # ---------------------------------------------------------- datos de cada tarjeta y de los filtros
    $ahora = Get-Date
    $orden = @{ grave = 0; atencion = 1; info = 2; ok = 3 }
    $sesiones = @($resultados | Sort-Object { Fecha $_.Inicio } -Descending)
    $tiempoJuego = @{}
    foreach ($r in $sesiones) { foreach ($j in @($r.Juegos)) { if ($j -and $j.Nombre) { $tiempoJuego[$j.Nombre] = [double]$tiempoJuego[$j.Nombre] + [double]$j.Seg } } }
    $listaJuegos = @($tiempoJuego.GetEnumerator() | Sort-Object Value -Descending | ForEach-Object { $_.Key })
    $claseJuego = @{}
    for ($k = 0; $k -lt $listaJuegos.Count; $k++) { $claseJuego[$listaJuegos[$k]] = 'm-j' + $k }

    $meses = [ordered]@{}
    foreach ($r in $sesiones) {
        $ini = Fecha $r.Inicio; $fin = Fecha $r.Fin
        $peor = 'ok'
        foreach ($h in @($r.Hallazgos)) { if ($h -and $orden[[string]$h.Nivel] -lt $orden[$peor]) { $peor = [string]$h.Nivel } }
        if ($r.Error) { $peor = 'grave' }
        $clases = New-Object System.Collections.Generic.List[string]
        if ($fin -ge $ahora.AddHours(-24)) { $clases.Add('p-24h') }
        if ($fin -ge $ahora.AddDays(-7)) { $clases.Add('p-7d') }
        if ($fin -ge $ahora.AddDays(-30)) { $clases.Add('p-30d') }
        $mes = 'p-' + $ini.ToString('yyyyMM', $inv)
        $clases.Add($mes)
        if (-not $meses.Contains($mes)) { $meses[$mes] = Mayuscula $ini.ToString('MMMM yyyy', $es) }
        if ($peor -eq 'grave' -or $peor -eq 'atencion') { $clases.Add('m-revisar') } else { $clases.Add('m-bien') }
        if ($r.Abrupto) { $clases.Add('m-brusco') }
        if (@(@($r.Sospechosos) | Where-Object { $_ }).Count -gt 0) { $clases.Add('m-sospechoso') }
        $juegosSes = @(@($r.Juegos) | Where-Object { $_ -and $_.Nombre })
        if ($juegosSes.Count -gt 0) { $clases.Add('m-juego') }
        foreach ($j in $juegosSes) { $clases.Add($claseJuego[$j.Nombre]) }
        $r | Add-Member -NotePropertyName Clases -NotePropertyValue $clases.ToArray() -Force
        $r | Add-Member -NotePropertyName Peor -NotePropertyValue $peor -Force
    }

    # Filtros: id, texto y la clase que deben tener las sesiones ('' = todas)
    $filtrosP = New-Object System.Collections.Generic.List[object]
    $filtrosP.Add(@{ Id = 'p-todo'; Texto = 'Todo'; Clase = '' })
    $filtrosP.Add(@{ Id = 'p-24h'; Texto = 'Últimas 24 horas'; Clase = 'p-24h' })
    $filtrosP.Add(@{ Id = 'p-7d'; Texto = 'Últimos 7 días'; Clase = 'p-7d' })
    $filtrosP.Add(@{ Id = 'p-30d'; Texto = 'Últimos 30 días'; Clase = 'p-30d' })
    if ($meses.Count -gt 1) { foreach ($m in $meses.Keys) { $filtrosP.Add(@{ Id = $m; Texto = $meses[$m]; Clase = $m }) } }
    $filtrosM = New-Object System.Collections.Generic.List[object]
    $filtrosM.Add(@{ Id = 'm-todas'; Texto = 'Todas'; Clase = '' })
    $filtrosM.Add(@{ Id = 'm-revisar'; Texto = 'Para revisar'; Clase = 'm-revisar' })
    $filtrosM.Add(@{ Id = 'm-brusco'; Texto = 'Con apagado brusco'; Clase = 'm-brusco' })
    $filtrosM.Add(@{ Id = 'm-sospechoso'; Texto = 'Con programas sospechosos'; Clase = 'm-sospechoso' })
    $filtrosM.Add(@{ Id = 'm-bien'; Texto = 'Todo bien'; Clase = 'm-bien' })
    $filtrosM.Add(@{ Id = 'm-juego'; Texto = 'Jugando'; Clase = 'm-juego' })
    foreach ($jn in $listaJuegos) { $filtrosM.Add(@{ Id = $claseJuego[$jn]; Texto = $jn; Clase = $claseJuego[$jn] }) }
    function Cuenta([string]$clase1, [string]$clase2) {
        return @($sesiones | Where-Object { ($clase1 -eq '' -or $_.Clases -contains $clase1) -and ($clase2 -eq '' -or $_.Clases -contains $clase2) }).Count
    }
    # Un filtro sin sesiones no se muestra (siempre queda «Todo» / «Todas»), ni un periodo que ya las tiene todas
    $filtrosP = @($filtrosP | Where-Object { $_.Clase -eq '' -or ((Cuenta $_.Clase '') -gt 0 -and (Cuenta $_.Clase '') -lt $sesiones.Count) })
    $filtrosM = @($filtrosM | Where-Object { $_.Clase -eq '' -or (Cuenta $_.Clase '') -gt 0 })

    # CSS de los filtros: cada botón marcado esconde las tarjetas que no tienen su clase
    $reglas = New-Object System.Text.StringBuilder
    foreach ($f in @($filtrosP) + @($filtrosM)) {
        $id = 'f-' + $f.Id
        [void]$reglas.Append('#' + $id + ':checked ~ .filtros label[for=' + $id + ']{background:var(--in-f);border-color:var(--in);color:var(--in);font-weight:600}')
        [void]$reglas.Append('#' + $id + ':focus-visible ~ .filtros label[for=' + $id + ']{outline:2px solid var(--in);outline-offset:2px}')
        if ($f.Clase) { [void]$reglas.Append('#' + $id + ':checked ~ .lista .ses:not(.' + $f.Clase + '){display:none}') }
    }
    # Combinaciones sin ninguna sesión: se muestra el aviso
    foreach ($p in $filtrosP) {
        foreach ($m in $filtrosM) {
            if ((Cuenta $p.Clase $m.Clase) -eq 0) { [void]$reglas.Append('#f-' + $p.Id + ':checked ~ #f-' + $m.Id + ':checked ~ .lista .vacio{display:block}') }
        }
    }
    [void]$reglas.Append('.cuenta::after{content:"Mostrando " counter(visibles) " de ' + $sesiones.Count + ' sesiones";}')

    # ---------------------------------------------------------- página principal
    $html = New-Object System.Text.StringBuilder
    [void]$html.Append((Cabecera-Html 'Informe del monitor de batería' $reglas.ToString()))
    [void]$html.Append('<main><h1>Informe del monitor de batería</h1><p class="tenue">Generado el ' + (Hx $ahora.ToString('dddd d ''de'' MMMM ''de'' yyyy, HH:mm', $es)) +
        ' · ' + $sesiones.Count + ' sesiones grabadas. Funciona sin internet: todo se queda en este equipo.</p>')

    if ($sesiones.Count -eq 0) {
        [void]$html.Append('<div class="tarjeta"><p>Todavía no hay sesiones grabadas. Abre el monitor (MonitorBateria.exe), déjalo grabando mientras usas el equipo y vuelve a pedir el informe.</p></div>')
    }
    else {
        $validas = @($sesiones | Where-Object { -not $_.Error })
        $totalSeg = [double](($validas | Measure-Object Duracion -Sum).Sum)
        $bruscos = @($sesiones | Where-Object { $_.Abrupto }).Count
        $revisar = @($sesiones | Where-Object { $_.Clases -contains 'm-revisar' }).Count
        # La salud más reciente según el chip de la batería; si no hay, la más reciente según Windows
        $conSalud = @($validas | Where-Object { $_.Salud -ne $null -and $_.SaludFuente -eq 'chip' } | Select-Object -First 1)
        if ($conSalud.Count -eq 0) { $conSalud = @($validas | Where-Object { $_.Salud -ne $null } | Select-Object -First 1) }
        $ultima = $sesiones[0]
        [void]$html.Append('<div class="tarjeta"><h2>Resumen de todas las sesiones</h2><div class="kpis">')
        function Kpi-Html([string]$e, [string]$v, [string]$nota, [string]$nivel) {
            return '<div class="kpi ' + $nivel + '"><div class="e">' + (Hx $e) + '</div><div class="v">' + (Hx $v) + '</div><div class="nota">' + (Hx $nota) + '</div></div>'
        }
        [void]$html.Append((Kpi-Html 'Sesiones' ([string]$sesiones.Count) ((Dur $totalSeg) + ' grabadas en total') ''))
        [void]$html.Append((Kpi-Html 'Apagados bruscos' ([string]$bruscos) 'con el monitor abierto' $(if ($bruscos -gt 0) { 'grave' } else { 'ok' })))
        [void]$html.Append((Kpi-Html 'Para revisar' ([string]$revisar) ('de ' + $sesiones.Count + ' sesiones tienen avisos') $(if ($revisar -gt 0) { 'atencion' } else { 'ok' })))
        $todosSosp = @($validas | ForEach-Object { @($_.Sospechosos) } | Where-Object { $_ } | Select-Object -Unique)
        $todosRev = @($validas | ForEach-Object { @($_.ARevisar) } | Where-Object { $_ } | Select-Object -Unique)
        $notaSosp = 'todo lo que se ejecutó tiene firma válida o es de programas instalados'
        if ($todosSosp.Count -gt 0) { $notaSosp = (@($todosSosp | Select-Object -First 3) -join ', ') + $(if ($todosSosp.Count -gt 3) { '...' } else { '' }) }
        elseif ($todosRev.Count -gt 0) { $notaSosp = 'ninguno, pero ' + $todosRev.Count + ' para revisar: ' + (@($todosRev | Select-Object -First 3) -join ', ') + $(if ($todosRev.Count -gt 3) { '...' } else { '' }) }
        [void]$html.Append((Kpi-Html 'Programas sospechosos' ([string]$todosSosp.Count) $notaSosp $(if ($todosSosp.Count -gt 0) { 'grave' } elseif ($todosRev.Count -gt 0) { 'atencion' } else { 'ok' })))
        if ($listaJuegos.Count -gt 0) {
            [void]$html.Append((Kpi-Html 'Juego más usado' $listaJuegos[0] ((Dur $tiempoJuego[$listaJuegos[0]]) + ' en total' + $(if ($listaJuegos.Count -gt 1) { ' · ' + $listaJuegos.Count + ' juegos' } else { '' })) ''))
        }
        if ($conSalud.Count -gt 0) {
            $sv = [double]$conSalud[0].Salud
            $notaSalud = 'capacidad que le queda, según ' + $(if ($conSalud[0].SaludFuente -eq 'chip') { 'el chip de la batería' } else { 'Windows' }) + ' el ' + (Fecha $conSalud[0].Inicio).ToString('dd/MM', $inv)
            [void]$html.Append((Kpi-Html 'Salud de la batería' (Fmt $sv 0 ' %') $notaSalud $(if ($sv -lt 40) { 'grave' } elseif ($sv -lt 60) { 'atencion' } else { '' })))
        }
        [void]$html.Append((Kpi-Html 'Última sesión' ((Fecha $ultima.Inicio).ToString('dd/MM HH:mm', $inv)) $(if ($ultima.EnCurso) { 'grabando ahora' } else { Dur $ultima.Duracion }) ''))
        [void]$html.Append('</div></div>')

        # Filtros + tarjetas: los botones de radio van justo antes, como hermanos, para que el CSS pueda usarlos
        [void]$html.Append('<div class="filtrado">')
        foreach ($p in $filtrosP) { [void]$html.Append('<input class="f" type="radio" name="periodo" id="f-' + $p.Id + '"' + $(if ($p.Clase -eq '') { ' checked' } else { '' }) + '>') }
        foreach ($m in $filtrosM) { [void]$html.Append('<input class="f" type="radio" name="mostrar" id="f-' + $m.Id + '"' + $(if ($m.Clase -eq '') { ' checked' } else { '' }) + '>') }
        [void]$html.Append('<div class="filtros tarjeta"><div class="grupo"><span>Cuándo</span>')
        foreach ($p in $filtrosP) { [void]$html.Append('<label for="f-' + $p.Id + '">' + (Hx $p.Texto) + '<b>' + (Cuenta $p.Clase '') + '</b></label>') }
        [void]$html.Append('</div><div class="grupo"><span>Mostrar</span>')
        foreach ($m in $filtrosM) { [void]$html.Append('<label for="f-' + $m.Id + '">' + (Hx $m.Texto) + '<b>' + (Cuenta $m.Clase '') + '</b></label>') }
        [void]$html.Append('</div><p class="tenue" style="margin:0;font-size:13px">Haz clic en un filtro para ver solo esas sesiones, y en una sesión para ver su resumen.</p></div>')

        [void]$html.Append('<div class="lista">')
        $primera = $true
        foreach ($r in $sesiones) {
            $ini = Fecha $r.Inicio; $fin = Fecha $r.Fin
            [void]$html.Append('<details class="ses ' + ($r.Clases -join ' ') + '" id="s-' + $r.Nombre + '"' + $(if ($primera) { ' open' } else { '' }) + '><summary>')
            $primera = $false
            [void]$html.Append('<span class="fecha">' + (Hx (Rango $ini $fin)) + '</span>')
            if ($r.Error) {
                [void]$html.Append('<span class="estado grave">No se pudo analizar</span></summary><div class="cuerpo"><p>' + (Hx $r.Error) + '</p><p class="tenue">Carpeta: ' + (Hx $r.Nombre) + '</p></div></details>')
                continue
            }
            [void]$html.Append('<span class="dato">' + (Hx $(if ($r.EnCurso) { 'en curso · ' + (Dur $r.Duracion) } else { Dur $r.Duracion })) + '</span>')
            if (-not $r.SinBateria -and $r.PctIni -ge 0) { [void]$html.Append('<span class="dato">Batería ' + $r.PctIni + ' % → ' + $r.PctFin + ' %</span>') }
            $juegosSes = @(@($r.Juegos) | Where-Object { $_ -and $_.Nombre } | ForEach-Object { $_.Nombre })
            if ($juegosSes.Count -gt 0) { [void]$html.Append('<span class="dato">' + (Hx ($juegosSes -join ', ')) + '</span>') }
            $avisos = @(@($r.Hallazgos) | Where-Object { $_ -and ($_.Nivel -eq 'grave' -or $_.Nivel -eq 'atencion') }).Count
            if ($r.Abrupto) { $pill = 'grave'; $txt = 'Apagado brusco' }
            elseif ($r.EnCurso) { $pill = 'info'; $txt = 'Grabando ahora' }
            elseif ($r.Peor -eq 'grave') { $pill = 'grave'; $txt = 'Problema grave' }
            elseif ($r.Peor -eq 'atencion') { $pill = 'atencion'; $txt = $(if ($avisos -eq 1) { '1 aviso' } else { [string]$avisos + ' avisos' }) }
            else { $pill = 'ok'; $txt = 'Todo bien' }
            [void]$html.Append('<span class="estado ' + $pill + '">' + (Hx $txt) + '</span></summary><div class="cuerpo">')
            [void]$html.Append('<p class="tenue">' + (Hx $r.Cierre) + '.</p>' + $r.Resumen)
            [void]$html.Append('<p><a class="boton" href="sesiones/' + $r.Nombre + '.html">Ver todo el detalle de esta sesión &rarr;</a></p></div></details>')
        }
        [void]$html.Append('<p class="vacio">Ninguna sesión cumple los dos filtros a la vez. Elige «Todo» o «Todas» en alguno de ellos.</p>')
        [void]$html.Append('<p class="cuenta"></p></div></div>')
    }
    [void]$html.Append('<p class="tenue">Informe generado en ' + (Fmt $cronometro.Elapsed.TotalSeconds 1 ' s') + '. Registros en ' + (Hx $Registros) + '.</p></main></body></html>')

    $salida = Join-Path $dirInformes 'informe.html'
    [IO.File]::WriteAllText($salida, $html.ToString(), $utf8)
    Write-Host ''
    Write-Host ('  Informe listo: {0} ({1:N1} s)' -f $salida, $cronometro.Elapsed.TotalSeconds) -ForegroundColor Green
    if (-not $NoAbrir) {
        # Con explorer.exe se abre en el navegador normal aunque el monitor esté como administrador
        try { Start-Process -FilePath (Join-Path $env:WINDIR 'explorer.exe') -ArgumentList ('"' + $salida + '"') }
        catch { Start-Process $salida }
        Start-Sleep -Seconds 2
    }
}
catch {
    Write-Host ''
    Write-Host ('  No se pudo generar el informe: ' + $_.Exception.Message) -ForegroundColor Red
    if (-not $NoAbrir) { [void](Read-Host '  Pulsa Enter para cerrar') }
    exit 1
}
