param(
    [Parameter(Mandatory = $false)]
    [string]$IdUsuario
)

#region Funciones de Conexión a Microsoft Graph

function Conectar-MicrosoftGraph {

    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string[]]$Ambitos = @("RoleManagement.Read.Directory", "Directory.Read.All")
    )

    try {
        if (-not (Get-MgContext)) {
            Write-Host "Conectando a Microsoft Graph..." -ForegroundColor Cyan
            Connect-MgGraph -Scopes $Ambitos
            Write-Host "Conexión establecida exitosamente" -ForegroundColor Green
        }
        else {
            Write-Verbose "Ya existe una conexión activa a Microsoft Graph"
        }
        return $true
    }
    catch {
        Write-Error "Error al conectar a Microsoft Graph: $_"
        return $false
    }
}

function Obtener-IdUsuarioActual {
   
    [CmdletBinding()]
    param()

    try {
        $contexto = Get-MgContext
        if (-not $contexto) {
            throw "No hay una conexión activa a Microsoft Graph"
        }

        $usuario = Get-MgUser -UserId $contexto.Account
        return $usuario.Id
    }
    catch {
        Write-Error "Error al obtener el ID del usuario actual: $_"
        return $null
    }
}

#endregion

#region Funciones de Gestión de Roles

function Obtener-AsignacionesRol {
   
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$IdUsuario
    )

    try {
        Write-Verbose "Obteniendo asignaciones de roles para el usuario: $IdUsuario"
        $asignaciones = Get-MgRoleManagementDirectoryRoleAssignment -Filter "principalId eq '$IdUsuario'"
        Write-Verbose "Se encontraron $($asignaciones.Count) asignaciones de roles"
        return $asignaciones
    }
    catch {
        Write-Error "Error al obtener asignaciones de roles: $_"
        return @()
    }
}

function Obtener-DefinicionRol {

    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$IdDefinicionRol
    )

    try {
        $rol = Get-MgRoleManagementDirectoryRoleDefinition -UnifiedRoleDefinitionId $IdDefinicionRol
        return $rol
    }
    catch {
        Write-Error "Error al obtener definición del rol: $_"
        return $null
    }
}

#endregion

#region Funciones de Unidades Administrativas

function Analizar-AmbitoDirectorio {

    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$AmbitoDirectorio
    )

    $resultado = [PSCustomObject]@{
        EsTenant = $false
        EsUA = $false
        IdUA = $null
        Descripcion = "Desconocido"
    }

    if ($AmbitoDirectorio -eq "/") {
        $resultado.EsTenant = $true
        $resultado.Descripcion = "/ (Nivel de tenant)"
    }
    elseif ($AmbitoDirectorio -like "/administrativeUnits/*") {
        $resultado.EsUA = $true
        $resultado.IdUA = $AmbitoDirectorio -replace "^/administrativeUnits/", ""
        $resultado.Descripcion = $AmbitoDirectorio
    }
    else {
        $resultado.Descripcion = $AmbitoDirectorio
    }

    return $resultado
}

function Obtener-UnidadAdministrativa {

    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$IdUA
    )

    try {
        $ua = Get-MgDirectoryAdministrativeUnit -AdministrativeUnitId $IdUA
        return $ua
    }
    catch {
        Write-Warning "No se pudo recuperar la unidad administrativa con ID: $IdUA"
        return $null
    }
}

#endregion

#region Funciones de Miembros de UA

function Obtener-MiembrosUA {

    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$IdUA
    )

    $listaMiembros = @()

    try {
        Write-Verbose "Obteniendo miembros de la UA: $IdUA"
        $miembros = Get-MgDirectoryAdministrativeUnitMember -AdministrativeUnitId $IdUA

        foreach ($miembro in $miembros) {
            $tipoMiembro = $miembro.AdditionalProperties['@odata.type']
            $detallesMiembro = Procesar-MiembroPorTipo -Miembro $miembro -TipoMiembro $tipoMiembro
            if ($detallesMiembro) {
                $listaMiembros += $detallesMiembro
            }
        }

        Write-Verbose "Se procesaron $($listaMiembros.Count) miembros"
    }
    catch {
        Write-Error "Error al obtener miembros de la UA: $_"
    }

    return $listaMiembros
}

function Procesar-MiembroPorTipo {

    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Miembro,

        [Parameter(Mandatory = $true)]
        [string]$TipoMiembro
    )

    try {
        switch ($TipoMiembro) {
            "#microsoft.graph.user" {
                return Obtener-DetallesUsuario -IdUsuario $Miembro.Id
            }
            "#microsoft.graph.group" {
                return Obtener-DetallesGrupo -IdGrupo $Miembro.Id
            }
            "#microsoft.graph.device" {
                return Obtener-DetallesDispositivo -IdDispositivo $Miembro.Id
            }
            default {
                return [PSCustomObject]@{
                    TipoMiembro = "Otro"
                    Nombre = $Miembro.Id
                    UPN = ""
                    TipoUsuario = ""
                    Puesto = ""
                    Habilitado = ""
                }
            }
        }
    }
    catch {
        Write-Warning "Error al procesar miembro: $_"
        return $null
    }
}

function Obtener-DetallesUsuario {

    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$IdUsuario
    )

    try {
        $usuario = Get-MgUser -UserId $IdUsuario -Property "DisplayName,UserPrincipalName,UserType,JobTitle,AccountEnabled"
        return [PSCustomObject]@{
            TipoMiembro = "Usuario"
            Nombre = $usuario.DisplayName
            UPN = $usuario.UserPrincipalName
            TipoUsuario = $usuario.UserType
            Puesto = $usuario.JobTitle
            Habilitado = $usuario.AccountEnabled
        }
    }
    catch {
        Write-Warning "Error al obtener detalles del usuario $IdUsuario : $_"
        return $null
    }
}

function Obtener-DetallesGrupo {

    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$IdGrupo
    )

    try {
        $grupo = Get-MgGroup -GroupId $IdGrupo -Property "DisplayName,Mail"
        return [PSCustomObject]@{
            TipoMiembro = "Grupo"
            Nombre = $grupo.DisplayName
            UPN = $grupo.Mail
            TipoUsuario = ""
            Puesto = ""
            Habilitado = ""
        }
    }
    catch {
        Write-Warning "Error al obtener detalles del grupo $IdGrupo : $_"
        return $null
    }
}

function Obtener-DetallesDispositivo {

    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$IdDispositivo
    )

    try {
        $dispositivo = Get-MgDevice -DeviceId $IdDispositivo -Property "DisplayName,OperatingSystem,DeviceId"
        return [PSCustomObject]@{
            TipoMiembro = "Dispositivo"
            Nombre = $dispositivo.DisplayName
            UPN = $dispositivo.OperatingSystem
            TipoUsuario = ""
            Puesto = ""
            Habilitado = ""
        }
    }
    catch {
        Write-Warning "Error al obtener detalles del dispositivo $IdDispositivo : $_"
        return $null
    }
}

#endregion

#region Funciones de Salida de Datos

function Mostrar-EnConsola {

    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [array]$Datos
    )

    foreach ($entrada in $Datos) {
        Write-Host "=============================" -ForegroundColor Cyan
        Write-Host "ID Unidad Administrativa           : $($entrada.IdUA)" -ForegroundColor White
        Write-Host "Nombre Unidad Administrativa       : $($entrada.NombreUA)" -ForegroundColor White
        Write-Host "Nombre del Rol                     : $($entrada.NombreRol)" -ForegroundColor Yellow
        Write-Host "Descripción                        : $($entrada.DescripcionRol)" -ForegroundColor White
        Write-Host "Ámbito                             : $($entrada.Ambito)" -ForegroundColor White
        Write-Host "=============================" -ForegroundColor Cyan

        if ($entrada.Miembros.Count -eq 0) {
            Write-Host "`n--- No hay miembros en la Unidad Administrativa ---`n" -ForegroundColor Gray
        }
        else {
            Write-Host "`n--- Miembros de la Unidad Administrativa $($entrada.NombreUA) [$($entrada.IdUA)] ---`n" -ForegroundColor Green
            foreach ($miembro in $entrada.Miembros) {
                Write-Host "$($miembro.TipoMiembro): $($miembro.Nombre) | UPN/Info: $($miembro.UPN) | Puesto: $($miembro.Puesto) | Habilitado: $($miembro.Habilitado)" -ForegroundColor White
            }
        }
        Write-Host ""
    }
}

#endregion

#region Lógica Principal del Script

# Conectar a Microsoft Graph si no está conectado
$conectado = Conectar-MicrosoftGraph
if (-not $conectado) {
    Write-Error "No se pudo establecer conexión con Microsoft Graph"
    exit 1
}

# Obtener ID de usuario si no se especificó
if (-not $IdUsuario) {
    Write-Host "Obteniendo ID del usuario actual..." -ForegroundColor Cyan
    $IdUsuario = Obtener-IdUsuarioActual
    if (-not $IdUsuario) {
        Write-Error "No se pudo obtener el ID del usuario actual"
        exit 1
    }
    Write-Host "Usuario ID: $IdUsuario" -ForegroundColor Green
}

# Obtener asignaciones de roles
Write-Host "`nObteniendo asignaciones de roles..." -ForegroundColor Cyan
$asignaciones = Obtener-AsignacionesRol -IdUsuario $IdUsuario

if ($asignaciones.Count -eq 0) {
    Write-Host "No se encontraron asignaciones de roles para este usuario." -ForegroundColor Yellow
    exit 0
}

Write-Host "Se encontraron $($asignaciones.Count) asignaciones de roles" -ForegroundColor Green

# Procesar cada asignación de rol
$datosSalida = @()

foreach ($asignacion in $asignaciones) {
    Write-Host "`nProcesando rol..." -ForegroundColor Cyan

    # Obtener definición del rol
    $rol = Obtener-DefinicionRol -IdDefinicionRol $asignacion.RoleDefinitionId

    if (-not $rol) {
        Write-Warning "No se pudo obtener la definición del rol, omitiendo..."
        continue
    }

    # Analizar el ámbito del directorio
    $infoAmbito = Analizar-AmbitoDirectorio -AmbitoDirectorio $asignacion.DirectoryScopeId

    $nombreUA = "No aplica"
    $idUA = "N/A"
    $listaMiembros = @()

    # Si el ámbito es una Unidad Administrativa, obtener sus detalles y miembros
    if ($infoAmbito.EsUA) {
        Write-Host "  - Obteniendo información de la Unidad Administrativa..." -ForegroundColor Cyan
        $ua = Obtener-UnidadAdministrativa -IdUA $infoAmbito.IdUA

        if ($ua) {
            $nombreUA = $ua.DisplayName
            $idUA = $ua.Id

            Write-Host "  - Obteniendo miembros de la Unidad Administrativa: $nombreUA" -ForegroundColor Cyan
            $listaMiembros = Obtener-MiembrosUA -IdUA $ua.Id
            Write-Host "  - Se encontraron $($listaMiembros.Count) miembros" -ForegroundColor Green
        }
        else {
            $nombreUA = "[No se pudo recuperar la UA]"
            $idUA = $infoAmbito.IdUA
        }
    }
    elseif ($infoAmbito.EsTenant) {
        $nombreUA = "No está vinculado a una Unidad Administrativa"
        $idUA = "N/A"
    }
    else {
        $nombreUA = "Ámbito desconocido"
        $idUA = $infoAmbito.IdUA
    }

    # Crear objeto con la información del rol
    $entradaRol = [PSCustomObject]@{
        NombreRol = $rol.DisplayName
        DescripcionRol = $rol.Description
        Ambito = $infoAmbito.Descripcion
        NombreUA = $nombreUA
        IdUA = $idUA
        Miembros = $listaMiembros
    }

    $datosSalida += $entradaRol
}

# Mostrar resultados en consola
Write-Host "`nMostrando resultados..." -ForegroundColor Cyan
Mostrar-EnConsola -Datos $datosSalida

Write-Host "`n¡Proceso completado exitosamente!" -ForegroundColor Green

#endregion
