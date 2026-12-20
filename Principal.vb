Imports System.Collections.Generic
Imports System.Data
Imports System.Data.OleDb
Imports System.Diagnostics
Imports System.Drawing
Imports System.IO
Imports System.Linq
Imports System.Windows.Forms
Imports ClosedXML.Excel

Public Class Principal

    Public CantPantallas, vPantallas, vCodigo, vContador, vCalculoVersion1, vCalculoVersion2, vCalculoVersion3 As Integer
    Public tipoSql, vtipoSql, respuesta As String
    Public rmse As New System.ComponentModel.ComponentResourceManager(Me.GetType())
    Public x As Integer = 315
    Public y As Integer = 30
    Public vWidth As Integer = 891
    Public vHeigth As Integer = 629
    Public idsDuplicadosEncontrados As Integer
    Public seHaActualizadoLaApp As Boolean = False
    Public esVersionDeLaStore As Boolean = False
    Dim textoMensaje As String


    ' 1. Constructor: Es el mejor sitio para fijar el idioma antes de que se vea nada
    Public Sub New()
        ' =========================================================================
        ' 💎 RESCATE ULTRA-TEMPRANO DEL IDIOMA DESDE EL REGISTRO
        ' =========================================================================
        Try
            Dim key As Microsoft.Win32.RegistryKey = Microsoft.Win32.Registry.CurrentUser.OpenSubKey("Software\ContaHogar")
            If key IsNot Nothing Then
                Dim regIdioma As String = key.GetValue("IdiomaGuardado")?.ToString()
                ' Si hay un idioma salvado en el registro, restauramos el setting local al vuelo
                If Not String.IsNullOrEmpty(regIdioma) Then
                    My.Settings.CulturaUsuario = regIdioma
                    My.Settings.Save()
                End If
                key.Close()
            End If
        Catch
            ' Cortafuegos por si acaso
        End Try

        ' Configura el idioma inicial de forma segura con el dato rescatado
        Dim cultura As String = My.Settings.CulturaUsuario
        System.Threading.Thread.CurrentThread.CurrentUICulture = New System.Globalization.CultureInfo(cultura)
        System.Threading.Thread.CurrentThread.CurrentCulture = New System.Globalization.CultureInfo(cultura)

        ' Esta llamada es vital (dibuja la pantalla en el idioma correcto)
        InitializeComponent()
    End Sub

    Public Sub RefrescarTextos()
        ' 1. Refrescar Labels, Botones y Título del Formulario Principal (Tu excelente bucle original)
        For Each ctrl As Control In Me.Controls
            Dim textoTraducido As String = My.Resources.ResourceManager.GetString(ctrl.Name)
            If Not String.IsNullOrEmpty(textoTraducido) Then
                ctrl.Text = textoTraducido
            End If
            If textoTraducido Is Nothing Then
                textoTraducido = rmse.GetString(ctrl.Name)
            End If
        Next

        ' =========================================================================
        ' 🌟 EL PUENTE RELACIONAL MULTIIDIOMA (Sincro en caliente para el extracto)
        ' =========================================================================
        ' Si el usuario cambió el idioma en Preferencias, obligamos a que el formulario 
        ' de Apuntes Contables (si está abierto en la RAM) pase de inmediato el traductor 
        ' por sus celdas para que el 'Saldo Inicial' mutre al alemán/catalán al instante.
        ' (Asegúrate de comprobar si tu clase de formulario se llama exactamente frmApuntesContables)
        For Each f As Form In Application.OpenForms
            If f.Name = "frmApuntesContables" OrElse f.Name = "ApuntesContables" Then
                ' Localizamos la rejilla viva (asumiendo que se llama DgvApuntes)
                Dim dgvContable As DataGridView = f.Controls.Find("DgvApuntes", True).FirstOrDefault()
                If dgvContable IsNot Nothing Then
                    ' Ejecutamos la rutina de tu módulo con la cultura en caliente ya actualizada
                    TraducirGridApuntesBD(dgvContable)
                End If
            End If
        Next

        ' 2. Llamar al refresco de menús de fábrica
        RefrescarMenus()
    End Sub

    Public Sub RefrescarMenus()
        ' 1. Inicializa el gestor de recursos del Formulario Principal
        Dim resources As New System.ComponentModel.ComponentResourceManager(GetType(Principal))
        ' 2. Bucle para los menús principales que están directamente en la barra
        For Each menuPrincipal As ToolStripMenuItem In Me.BarraDeMenu.Items.OfType(Of ToolStripMenuItem)()
            ' Traduce el texto del menú principal (ej: "Archivo")
            resources.ApplyResources(menuPrincipal, menuPrincipal.Name)
            ' 3. Llama a la función mágica para que revise todos los subniveles hacia abajo
            TraducirSubMenusRecursivo(menuPrincipal, resources)
        Next
        ' 3. Recorre todos los elementos de la barra de herramientas
        For Each item As ToolStripItem In BarraDeHerramientas.Items
            ' Busca si existe la traducción para el ToolTipText de este botón específico
            Dim textoTraducido As String = resources.GetString(item.Name & ".Text")
            ' Si encuentra la traducción, la aplica de inmediato
            If Not String.IsNullOrEmpty(textoTraducido) Then
                item.ToolTipText = textoTraducido
            End If
            'MsgBox("Buscando traducción para: " & item.Name & ".ToolTipText" & vbCrLf & "Traducción encontrada: " & If(String.IsNullOrEmpty(textoTraducido), "No encontrada", textoTraducido))
        Next
        ' 4. Refresca la barra de inmediato para aplicar los cambios visuales
        BarraDeHerramientas.Refresh()
    End Sub

    Private Sub TraducirSubMenusRecursivo(menuPadre As ToolStripMenuItem, resources As System.ComponentModel.ComponentResourceManager)
        ' Recorre todos los subelementos del menú actual
        For Each subMenu As ToolStripMenuItem In menuPadre.DropDownItems.OfType(Of ToolStripMenuItem)()
            ' Traduce el submenú actual (Nivel 2, Nivel 3, etc.)
            resources.ApplyResources(subMenu, subMenu.Name)
            ' RECURSIVIDAD: El submenú se convierte en padre y busca si tiene sus propios hijos
            TraducirSubMenusRecursivo(subMenu, resources)
        Next
    End Sub

    Private Sub ActualizarItemMenu(ByVal item As ToolStripItem)
        ' Busca el texto por el nombre del objeto (ej: "ArchivoToolStripMenuItem")
        Dim texto As String = My.Resources.ResourceManager.GetString(item.Name)
        If Not String.IsNullOrEmpty(texto) Then item.Text = texto

        ' Si tiene submenús (hijos), los recorre recursivamente
        If TypeOf item Is ToolStripMenuItem Then
            For Each subItem As ToolStripItem In DirectCast(item, ToolStripMenuItem).DropDownItems
                ActualizarItemMenu(subItem)
            Next
        End If
    End Sub

    Private Sub Principal_Load(sender As Object, e As EventArgs) Handles MyBase.Load

        ' =========================================================================
        ' 💎 PASO 2: RECUPERACIÓN INDESTRUCTIBLE DESDE EL REGISTRO (AL ARRANCAR)
        ' =========================================================================
        Try
            Dim key As Microsoft.Win32.RegistryKey = Microsoft.Win32.Registry.CurrentUser.OpenSubKey("Software\ContaHogar")

            If key IsNot Nothing Then
                ' 1. COMPROBACIÓN DE LICENCIA COMPREDA (Nuestra primera batalla)
                Dim esPremium As String = key.GetValue("LicenciaPremium")?.ToString()
                If esPremium = "SI" Then
                    My.Settings.LicenciaActivada = True ' Restauramos el setting local al vuelo
                End If

                ' 2. RECUPERAR IDIOMA GUARDADO
                ' Ya se hace en el constructor

                ' 3. 🎨 RECUPERAR PREFERENCIA DEL MENÚ CON COLORES
                Dim menuSinColor As String = key.GetValue("MenuSinColores")?.ToString()
                If menuSinColor = "SI" Then
                    My.Settings.MenuColores = False
                    BarraYMenuConColores.Checked = False
                ElseIf menuSinColor = "NO" Then
                    My.Settings.MenuColores = True
                    BarraYMenuConColores.Checked = True
                End If
                ' Forzamos a que el menú adopte el color recuperado de inmediato
                CambiarColorBarraMenu()

                ' 4. RECUPERAR POSICIÓN Y MEDIDAS DE LA VENTANA

                Dim rLeft As String = key.GetValue("Ventana_Left")?.ToString()
                Dim rTop As String = key.GetValue("Ventana_Top")?.ToString()
                Dim rWidth As String = key.GetValue("Ventana_Width")?.ToString()
                Dim rHeight As String = key.GetValue("Ventana_Height")?.ToString()

                ' Si existen coordenadas previas en el registro, recolocamos la ventana
                If Not String.IsNullOrEmpty(rLeft) AndAlso Not String.IsNullOrEmpty(rTop) Then
                    ' Cambiamos la propiedad a manual para poder gobernar los píxeles
                    Me.StartPosition = FormStartPosition.Manual

                    x = Convert.ToInt32(rLeft)
                    y = Convert.ToInt32(rTop)
                    vWidth = Convert.ToInt32(rWidth)
                    vHeigth = Convert.ToInt32(rHeight)

                    My.Settings.PantallaAncho = vWidth
                    My.Settings.PantallaAlto = vHeigth
                    My.Settings.Posicion = $"{{X={x}, Y={y}}}"
                    My.Settings.Save()
                End If

                ' =========================================================================
                ' 4. RECUPERAR EL PATH DE LA EXPORTACIÓN DE EXCEL (¡Corregido!)
                ' =========================================================================
                ' Leemos SIEMPRE lo que dice el registro primero
                Dim rutaDocumentos As String = key.GetValue("RutaExportacionExcel")?.ToString()

                ' Si el registro tiene una ruta válida, la grabamos en los Settings
                If Not String.IsNullOrEmpty(rutaDocumentos) Then
                    My.Settings.PathExportar = rutaDocumentos
                Else
                    ' Si el registro vino vacío por culpa de la actualización de la Tienda, 
                    ' y tus Settings locales están vacíos, le damos una ruta por defecto segura
                    If String.IsNullOrEmpty(My.Settings.PathExportar) Then
                        My.Settings.PathExportar = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)
                    End If
                End If
                My.Settings.Save()
                key.Close()
            End If
        Catch ex As Exception
            ' Cortafuegos silencioso para arrancar pase lo que pase
        End Try

        Me.StartPosition = FormStartPosition.Manual

        'My.Settings.vPantalla = Date.MinValue  ' Para limpiar la fecha de prueba y reiniciar el periodo de evaluación

        ' =========================================================================
        ' 🎯 FIJADOR DE CULTURA INDESTRUCTIBLE: INMUNE A LA AMNESIA DE LA STORE
        ' =========================================================================
        Try
            ' 1. Interrogamos al búnker de las Settings para saber qué idioma prefiere el usuario
            Dim idiomaGuardado As String = My.Settings.CulturaUsuario.ToString().Trim().ToLower()

            ' 2. Si hay una cultura real registrada, forzamos a los hilos de la CPU a obedecerla
            If Not String.IsNullOrEmpty(idiomaGuardado) Then
                Dim culturaEspecifica As New System.Globalization.CultureInfo(idiomaGuardado)

                ' Seteamos la cultura de interfaz y de formatos relacionales al unísono
                System.Threading.Thread.CurrentThread.CurrentUICulture = culturaEspecifica
                System.Threading.Thread.CurrentThread.CurrentCulture = culturaEspecifica
            End If

        Catch ex As Exception
            ' Cortafuegos silencioso por si el PC estuviera virgen en el primer inicio
        End Try

        ActualizarTextosFormulario(Me)
        RefrescarMenus()

        ' =========================================================================
        ' 🛡️ RADAR DE DETECCIÓN DE ACTUALIZACIONES UNIVERSAL (MSI, MSIX y Debug)
        ' =========================================================================
        ' 1. El estándar nativo de .NET para recuperar configuraciones previas de la Store
        If My.Settings.UpgradeRequired Then
            My.Settings.Upgrade()
            My.Settings.UpgradeRequired = False
            My.Settings.Save()
        End If

        ' 2. ¡EL ESCUDO COMPLEMENTARIO PARA EL MSI!
        ' Comparamos la versión guardada en el disco contra la versión actual de esta compilación
        Dim versionActualCompilacion As String = My.Settings.Version.Trim()
        Dim versionGuardadaEnDisco As String = My.Settings.UltimaVersionEjecutada.Trim()
        'MsgBox("Versión actual de compilación: " & versionActualCompilacion & vbCrLf &
        '       "Versión guardada en disco: " & versionGuardadaEnDisco, MsgBoxStyle.Information, "Depuración de versiones")
        If versionGuardadaEnDisco <> versionActualCompilacion Then
            ' ¡ALERTA DE ACTUALIZACIÓN DETECTADA! Da igual si viene de la Store o de un instalador .msi
            seHaActualizadoLaApp = True

            ' Asentamos la nueva versión en los settings para que no vuelva a saltar en el próximo arranque
            My.Settings.UltimaVersionEjecutada = versionActualCompilacion
            My.Settings.Save()
        End If

        ' =========================================================================
        ' 🛡️ RADAR DE ENTORNO EN MEMORIA (Inmune a la virtualización MSIX)
        ' =========================================================================
        'Dim esVersionDeLaStore As Boolean = False

        Try
            ' Interrogamos a la RAM del sistema operativo buscando la firma del contenedor de la Store
            Dim ServerName As String = Environment.GetEnvironmentVariable("SS_SERVER_NAME")
            Dim AppIdStore As String = Environment.GetEnvironmentVariable("APP_POOL_ID")

            ' El truco definitivo y dócil para Windows 11/10 empaquetado:
            ' Cuando corre en la Store, Windows genera un token de entorno con el ID del paquete.
            ' Si contiene la palabra "WindowsApps" o existe una identidad de manifiesto activa:
            Dim rutaEjecucion As String = AppDomain.CurrentDomain.BaseDirectory.ToLower()

            ' COMPROBACIÓN REINA: Interrogamos al sistema si estamos bajo el ala de WindowsApps
            If rutaEjecucion.Contains("windowsapps") OrElse Not String.IsNullOrEmpty(Environment.GetEnvironmentVariable("AppPackageId")) Then
                esVersionDeLaStore = True
            Else
                ' SEGURIDAD EXTRA: Intentamos leer una propiedad del hilo de ejecución del paquete
                ' Si estamos en la Store, esta variable de entorno no vendrá vacía
                Dim packageFamily As String = Environment.GetEnvironmentVariable("RE_PACKAGE_FAMILY_NAME")
                If Not String.IsNullOrEmpty(packageFamily) Then
                    esVersionDeLaStore = True
                End If
            End If

            ' =====================================================================
            ' 🎯 EL PLAN DE RESPALDO DEFINITIVO (Por si las variables fallan)
            ' =====================================================================
            ' Si las variables de arriba vienen mudas, usamos el detector por token de registro de Windows nativo.
            ' Access y la Store se llevan de lujo con este chivato dócil:
            If Not esVersionDeLaStore Then
                ' Buscamos si el hilo actual contiene la marca de aislamiento "msix" o "appx"
                If System.Diagnostics.Process.GetCurrentProcess().MainModule.FileName.ToLower().Contains("windowsapps") Then
                    esVersionDeLaStore = True
                End If
            End If

        Catch ex As Exception
            ' Salvavidas: si da cualquier error de permisos, asumimos que es el .msi clásico
            esVersionDeLaStore = False
        End Try

        ' =========================================================================
        ' ⭐ GESTIÓN DEL BOTÓN DE LAS 5 ESTRELLAS Y EL MENÚ DE AYUDA
        ' =========================================================================
        If esVersionDeLaStore Then
            ' CASO A: Versión Premium de la Store. Encendemos los accesos
            BtnEstrella.Enabled = True
            ValorarToolStripMenuItem.Enabled = True
        Else
            ' CASO B: Instalador clásico .msi. Apagamos de forma dócil los botones
            BtnEstrella.Enabled = False
            ValorarToolStripMenuItem.Enabled = False
        End If

        My.Settings.Version = "3.5.3"
        My.Settings.Save()

        ' *************** IMPORTANTE: MODO DEBUG vs RELEASE ***********************
        ' Mientras se MODIFICA el código, para que no busque en PCloud, hay que trabajar con DEBUG, no con RELEASE.
        ' En RELEASE busca actualización en PCloud.
        ' Para Compilar para MSIX o MSI, hay que compilar en RELEASE.

        ' Dejar en False para que no muestre el mensaje de Softonic al arrancar, en True mostrará el mensaje de Softonic
        vEsVersionDemoSoftonic = False

        ' ================================================
        ' 🔒 EL CORTAFUEGOS COMERCIAL INTELIGENTE POR RUTA
        ' ================================================

        ' 🎪 VARIABLES TRAMPA DE TESTEO (Bórralas o coméntalas tras la prueba)
        'Dim esInstalacionStore As Boolean = True ' Forzamos a la CPU a creer que viene de la Store
        'My.Settings.FechaPrimerArranque = Date.Now.AddDays(-40) ' Simulamos que se instaló hace 40 días

        Try
            ' 1. RADAR DE LA STORE POR TEXTO DE RUTA: 
            ' Las aplicaciones de la Microsoft Store corren siempre dentro del búnker "windowsapps".
            ' Si el texto de la ruta contiene esa palabra, sabemos al 100% que el usuario viene de la Store.
            ' Si viene de tu instalador .msi tradicional (VIP), dará False y pasará de largo volando.
            Dim rutaEjecucion As String = AppDomain.CurrentDomain.BaseDirectory.ToLower()
            Dim esInstalacionStore As Boolean = rutaEjecucion.Contains("windowsapps")

            '🛡️ CONTROL PARA INSTALACIÓN TRADICIONAL (TUS CLIENTES VIP / .MSI)
            If Not esInstalacionStore Then
                'MsgBox("¡MAESTRO! Al estar aquí dentro, Visual Studio solo ejecutará este chivato si el programa corre fuera de la Store. ¡Cero comentarios manuales en el código!")
                VisibleBtnPayPal()
                VerificarActualizacionesVIP(Me)
                'MsgBox("¡Bienvenido a ContaHogar 3.0 Premium!" & vbCrLf &
                ' "Estás ejecutando la versión tradicional de instalación VIP (.msi)." & vbCrLf &
                ' "El programa no aplicará el candado de 30 días ni la verificación de Store.", MsgBoxStyle.Information, "ContaHogar 3.0 Premium")
            End If

            ' 2. 🛡️ EL ESCUDO: El candado de los 30 días SOLO muerde si el usuario es de la Store
            'If esInstalacionStore AndAlso My.Settings.LicenciaActivada = False Then

            '    ' ¿Es la primera vez en la vida que abre el programa? Sembramos la fecha de inicio
            '    If My.Settings.FechaPrimerArranque = #1/1/0001# Then
            '        My.Settings.FechaPrimerArranque = Date.Now
            '        My.Settings.Save()
            '    End If
            '    ' Calculamos matemáticamente cuántos días reales han transcurrido en el disco duro
            '    Dim diasEvaluacion As Integer = CInt(DateDiff(DateInterval.Day, My.Settings.FechaPrimerArranque, Date.Now))
            '    vDiasRestantesDemoSoftonic = diasEvaluacion

            '    ' 🪓 EL HACHAZO: Si los días superan el mes de gracia, cerramos el grifo comercial
            '    If diasEvaluacion > 30 Then
            '        Dim msgVencido As String = rmse.GetString("PeriodoVencido")
            '        MsgBox(msgVencido, MsgBoxStyle.Critical, rmse.GetString("$this.Text") & " Premium")

            '        Dim vinculoProfundo As String = "ms-windows-store://pdp/?ProductId=9mwdq6fk2p72"
            '        Try
            '            System.Diagnostics.Process.Start(New System.Diagnostics.ProcessStartInfo(vinculoProfundo) With {.UseShellExecute = True})
            '        Catch ex As Exception
            '            System.Diagnostics.Process.Start(New System.Diagnostics.ProcessStartInfo("https://microsoft.com") With {.UseShellExecute = True})
            '        End Try
            '        Application.Exit()
            '        Return
            '    Else
            '        ' ======================================
            '        ' 🚀 EL CHIVATO VISUAL DE LA REVOLUCIÓN
            '        ' ======================================
            '        ' Si el usuario de la Store está dentro del mes de gracia (días <= 30),
            '        ' invocamos tu función interna para que le pinte arriba en la barra de título (Me.Text)
            '        ' los días restantes en catalán, castellano o inglés de forma 100% elegante.
            '        VerificarPruebaInterna()
            '    End If
            'End If
        Catch ex As Exception
            ' Cortafuegos preventivo
        End Try

        ' Leemos los Settings para mostrar o no la Barra de Herramientas, la Barra de Estado y el Color en las Barras
        If My.Settings.BarraHerramientas = True Then
            BarraDeHerramientasMenu.Checked = True
            Cambiarbarraherramientas()
        Else
            BarraDeHerramientasMenu.Checked = False
            Cambiarbarraherramientas()
        End If
        If My.Settings.BarraEstado = True Then
            BarraDeEstadoMenu.Checked = True
            Cambiarbarraestado()
        Else
            BarraDeEstadoMenu.Checked = False
            Cambiarbarraestado()
        End If
        If My.Settings.MenuColores = True Then
            BarraYMenuConColores.Checked = True
            CambiarColorBarraMenu()
        Else
            BarraYMenuConColores.Checked = False
            CambiarColorBarraMenu()
        End If
        If My.Settings.LogoBuho = True Then
            LogoBuhoVisibleToolStripMenuItem.Checked = True
            PictureBox1.Visible = True
        Else
            LogoBuhoVisibleToolStripMenuItem.Checked = False
            PictureBox1.Visible = False
        End If

        '********************************************************************************************************
        ' 🚀 ARRANQUE INTELIGENTE MODO MSIX CON PUENTE DE RESCATE (Sustitución de vRuta)
        '********************************************************************************************************
        ' 1. Definimos la NUEVA RUTA oficial, libre de derechos, dentro de "Mis Documentos" (Recomendado para MSIX)
        Dim carpetaDocumentos As String = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)
        Dim carpetaAppOficial As String = IO.Path.Combine(carpetaDocumentos, "ContaHogar3.0")
        Dim archivoBdDestino As String = IO.Path.Combine(carpetaAppOficial, "ContaHogar.mdb")

        ' 2. Capturamos milimétricamente tu RUTA ANTERIOR de AppData\Roaming para rescatar datos de usuarios viejos
        Dim appDataPathViejo As String = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData)
        Dim carpetaDBVieja As String = IO.Path.Combine(appDataPathViejo, "A.Oberholzer", "ContaHogar3.0")
        Dim archivoBdAppDataVieja As String = IO.Path.Combine(carpetaDBVieja, "ContaHogar.mdb")

        ' =========================================================================
        ' 🎯 PASO 3: CREACIÓN DE LA CARPETA EN DOCUMENTOS CON CORTAFUEGOS ANTIVIRUS
        ' =========================================================================
        Try
            If Not Directory.Exists(carpetaAppOficial) Then
                Directory.CreateDirectory(carpetaAppOficial)
            End If
        Catch ex As UnauthorizedAccessException
            MsgBox(resManager.GetString("Error_Permisos_Antivirus"), MsgBoxStyle.Critical, resManager.GetString("ControlSeguridadWindows"))
            Application.Exit()
            Exit Sub
        Catch ex As Exception
            carpetaAppOficial = carpetaDocumentos
            archivoBdDestino = IO.Path.Combine(carpetaAppOficial, "ContaHogar.mdb")
        End Try

        ' =========================================================================
        ' 🎯 EL ESCUDO DE ACERO: BLINDAJE INTEGRAL CONTRA ACTUALIZACIONES
        ' =========================================================================
        If File.Exists(archivoBdDestino) Then
            ' 🛡️ Si el archivo existe con sus apuntes, PROHIBIDO TOCAR NADA.
            My.Settings.PrimerArranqueNuevaEra = False
            My.Settings.Save()
        Else
            Try
                ' ESCENARIO B: ¿El usuario tiene un histórico real esperándole en Roaming de la era clásica?
                If File.Exists(archivoBdAppDataVieja) Then
                    File.Copy(archivoBdAppDataVieja, archivoBdDestino, False)
                Else
                    ' ESCENARIO A: Es un usuario nuevo o limpio. Sembramos la base de datos de fábrica.
                    Dim archivoBdOrigenRuta As String = IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "ContaHogar.mdb")
                    If File.Exists(archivoBdOrigenRuta) Then
                        File.Copy(archivoBdOrigenRuta, archivoBdDestino, False)
                    End If
                End If

                My.Settings.PrimerArranqueNuevaEra = False
                My.Settings.Save()
            Catch ex As Exception
                MsgBox(rmse.GetString("ErrorCriticoPuenteRescate") & ": " & ex.Message, MsgBoxStyle.Critical)
            End Try
        End If

        ' =========================================================================
        ' 🌟 6. ASENTAMOS LAS VARIABLES GLOBALES DEL TALLER
        ' =========================================================================
        carpetaDB = carpetaAppOficial
        vRuta = archivoBdDestino

        'My.Settings.RutaBD = vRuta
        'My.Settings.Save()

        ' =========================================================================
        ' 🛡️ ESCUDO MULTIEMPRESA INTEGRADO CON AUTO-REPARACIÓN DE HUÉRFANOS
        ' =========================================================================
        Dim archivoUsuariosMdb As String = IO.Path.Combine(carpetaAppOficial, "usuarios.mdb")

        ' Sembramos la plantilla de usuarios si no existe (Tu código intacto)
        If Not File.Exists(archivoUsuariosMdb) Then
            Try
                Dim plantillaUsuariosOrigen As String = IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "usuarios.mdb")
                If File.Exists(plantillaUsuariosOrigen) Then
                    File.Copy(plantillaUsuariosOrigen, archivoUsuariosMdb, False)
                End If
            Catch : End Try
        End If

        ' =========================================================================
        ' 🔍 RADAR SINCRO: Verificamos archivos físicos vs registros en base de datos
        ' =========================================================================
        If File.Exists(archivoUsuariosMdb) Then
            Dim connCentral As New OleDb.OleDbConnection("Provider=Microsoft.Jet.Oledb.4.0; Data Source=" & archivoUsuariosMdb & ";")
            Try
                connCentral.Open()

                ' =========================================================================
                ' 🧽 LIMPIEZA DE FANTASMAS: Vaciamos la tabla manteniendo rígidamente al ADMIN
                ' =========================================================================
                ' Borramos cualquier registro cuyo IdUsuario sea mayor que 1. Así limpiamos el rastro
                ' de archivos borrados a mano en caliente antes de volver a escanear el disco.
                Using cmdLimpiarFantasmas As New OleDb.OleDbCommand("DELETE FROM usuarios WHERE IdUsuario > 1", connCentral)
                    cmdLimpiarFantasmas.ExecuteNonQuery()
                End Using

                ' 1. Escaneamos la carpeta física en busca de bases de datos de usuarios (.mdb)
                Dim archivosEnDisco() As String = Directory.GetFiles(carpetaAppOficial, "*.mdb")

                For Each rutaFichero As String In archivosEnDisco
                    Dim nombreFichero As String = Path.GetFileName(rutaFichero).ToLower()

                    ' Saltamos el archivo de control central y el principal de Admin por lógica
                    If nombreFichero = "usuarios.mdb" Then Continue For
                    If nombreFichero = "contahogar.mdb" Then Continue For

                    ' Interrogamos al búnker para ver si este archivo ya está registrado (Salvavidas)
                    Dim existeRegistro As Boolean = False
                    Using cmdCheckFichero As New OleDb.OleDbCommand("SELECT COUNT(*) FROM usuarios WHERE LCase(ArchivoMdb) = ?", connCentral)
                        cmdCheckFichero.Parameters.Add("?", OleDbType.VarChar).Value = nombreFichero
                        existeRegistro = (Convert.ToInt32(cmdCheckFichero.ExecuteScalar()) > 0)
                    End Using

                    ' Si el archivo físico real no está en la tabla, lo inyectamos de forma limpia
                    If Not existeRegistro Then
                        Dim nombreUsuarioAuto As String = Path.GetFileNameWithoutExtension(rutaFichero)
                        ' Homogeneizamos el nombre visual de la interfaz quitando guiones bajos
                        nombreUsuarioAuto = nombreUsuarioAuto.Replace("_", " ")

                        Using cmdInsertHuérfano As New OleDb.OleDbCommand("INSERT INTO usuarios (NombreUsuario, ArchivoMdb) VALUES (?, ?)", connCentral)
                            cmdInsertHuérfano.Parameters.Add("?", OleDbType.VarChar).Value = nombreUsuarioAuto
                            cmdInsertHuérfano.Parameters.Add("?", OleDbType.VarChar).Value = nombreFichero
                            cmdInsertHuérfano.ExecuteNonQuery()
                        End Using
                    End If
                Next

                ' 2. Ahora que la tabla refleja matemáticamente la realidad del disco, contamos de forma segura
                cuentaEmpresas = 0
                Using cmdCount As New OleDb.OleDbCommand("SELECT COUNT(*) FROM usuarios", connCentral)
                    cuentaEmpresas = Convert.ToInt32(cmdCount.ExecuteScalar())
                End Using

                ' Si solo hay uno, capturamos su nombre técnico para el tiro directo clásico
                If cuentaEmpresas = 1 Then
                    Using cmdSingle As New OleDb.OleDbCommand("SELECT ArchivoMdb FROM usuarios", connCentral)
                        archivoAConectar = Convert.ToString(cmdSingle.ExecuteScalar())
                    End Using
                End If
                connCentral.Close()
            Catch
                cuentaEmpresas = 1
                archivoAConectar = "ContaHogar.mdb"
                If connCentral.State <> ConnectionState.Closed Then connCentral.Close()
            End Try
        Else
            cuentaEmpresas = 1
        End If

        ' =========================================================================
        ' 🎛️ CONTROLADOR CENTRAL DE TRÁFICO VISUAL
        ' =========================================================================
        If cuentaEmpresas <= 1 Then
            ' CASO 1: Uniusuario clásico. Forzamos la variable vRuta al archivo único y conectamos directo
            vRuta = IO.Path.Combine(carpetaAppOficial, archivoAConectar)
            My.Settings.RutaBD = vRuta
            My.Settings.Save()

            Conectarse("AccessMdb")
            Dim nombreFila As String = System.IO.Path.GetFileNameWithoutExtension(vRuta)
            If nombreFila.ToLower() = "contahogar" Then nombreFila = "Admin"
            txtAvisoBdActiva = nombreFila.ToUpper()
        Else
            ' CASO 2: Multiempresa Premium. Abrimos el selector estilo GesFácil
            vEmpresasExistentes = cuentaEmpresas ' Pasamos el número a la variable global de tu título

            ' Lanzamos la ventana Cabecera en modo diálogo síncrono. Bloquea el hilo hasta que el usuario elija
            frmCabecera.ShowDialog()

            ' Sincronizamos preventivamente la variable antes del Conectarse
            Dim nombreFila As String = System.IO.Path.GetFileNameWithoutExtension(vRuta)
            If nombreFila.ToLower() = "contahogar" Then nombreFila = "Admin"
            txtAvisoBdActiva = nombreFila.ToUpper()

            Conectarse("AccessMdb")
        End If
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")

        '' =========================================================================
        '' 🎯 5. SIEMBRA O ACTUALIZACIÓN AUTOMÁTICA DE MANUALES Y HISTORIAL (MSIX)
        '' =========================================================================
        'Dim documentosPDF() As String = {"Ayuda_ContaHogar_ES.pdf", "Help_ContaHogar_EN.pdf", "Ajuda_ContaHogar_CAT.pdf", "Version.pdf"}

        'For Each nombrePDF As String In documentosPDF
        '    ' 🚀 CAMBIO CLAVE: Cambiado de Application.StartupPath a AppDomain.CurrentDomain.BaseDirectory
        '    Dim rutaOrigenFabrica As String = IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, nombrePDF)
        '    Dim rutaDestinoBunker As String = IO.Path.Combine(carpetaAppOficial, nombrePDF)

        '    Try
        '        If File.Exists(rutaOrigenFabrica) Then
        '            File.Copy(rutaOrigenFabrica, rutaDestinoBunker, True)
        '        End If
        '    Catch ex As Exception
        '        ' Cortafuegos silencioso
        '    End Try
        'Next

        ' =========================================================================
        ' 🎯 5. SIEMBRA O ACTUALIZACIÓN AUTOMÁTICA DE MANUALES EN 7 IDIOMAS (MSIX)
        ' =========================================================================
        Dim documentosPDF() As String = {
    "Politica de Privacidad.pdf",
    "Ayuda_ContaHogar_ES.pdf",
    "Help_ContaHogar_EN.pdf",
    "Ajuda_ContaHogar_CAT.pdf",
    "Hilfe_ContaHogar_DE.pdf",
    "Aide_ContaHogar_FR.pdf",
    "Guida_ContaHogar_IT.pdf",
    "Ajuda_ContaHogar_PT.pdf",
    "Manual_Importacion_Bancaria_ES.pdf",
    "Manual_Transaccions_Bancaries_CAT.pdf",
    "Bank_Transactions_Manual_EN.pdf",
    "Handbuch_Banktransaktionen_DE.pdf",
    "Manuel_transactions_bancaires_FR.pdf",
    "Manuale_Transazioni_Bancarie_IT.pdf",
    "Manual_Transaçoes_Bancos_PT.pdf",
    "Cronologia_versioni_IT.pdf",
    "Historial_Versiones_ES.pdf",
    "Historial_versions_CAT.pdf",
    "Historico_Versoes_PT.pdf",
    "Historique_versions_FR.pdf",
    "Version_History_EN.pdf",
    "Versionsgeschichte_DE.pdf"
}

        For Each nombrePDF As String In documentosPDF
            Dim rutaOrigenFabrica As String = IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, nombrePDF)
            Dim rutaDestinoBunker As String = IO.Path.Combine(carpetaAppOficial, nombrePDF)

            Try
                If File.Exists(rutaOrigenFabrica) Then
                    File.Copy(rutaOrigenFabrica, rutaDestinoBunker, True)
                End If
            Catch ex As Exception
                ' Cortafuegos silencioso por si el usuario tiene algún PDF abierto
            End Try
        Next


        ' =========================================================================
        ' 🎨 POSICIONAMIENTO LIMPIO Y SEGURO DE LA VENTANA (¡Simplificado!)
        ' =========================================================================
        ' 1. Si el usuario guardó que prefiere arrancar con el tamaño del último cierre
        If My.Settings.PantallaCierre = True Then
            ' Como ya recuperamos X, Y, vWidth y vHeigth del registro en el Paso 2:
            Me.StartPosition = FormStartPosition.Manual

            ' Parachoques de seguridad rígido: Evitamos el techo 0 o posiciones negativas invisibles
            If y <= 0 Then y = 30
            If x < 0 Then x = 0

            Me.Location = New Point(x, y)
            Me.Size = New Size(vWidth, vHeigth)
        End If

        ' 2. Regla de Pantalla Completa
        If My.Settings.PantallaCompleta = True Then
            Me.WindowState = FormWindowState.Maximized
        End If
        ' =========================================================================

        VerificarYActualizarEstructuraBD()

        'Buscamos Ejercicio
        '******************
        vAñoActual = Date.Now.Year
        cmdMdb1cr.Connection = conexion1
        cmdMdb1cr.CommandType = CommandType.Text
        cmdMdb1cr.CommandText = "Select * FROM ejercicios"
        cmdMdb1cr.CommandText += " WHERE ejercicios.EjercicioEJE = " & vAñoActual.ToString
        Try
            drMdb1 = cmdMdb1cr.ExecuteReader()
            If drMdb1.HasRows Then
                While drMdb1.Read()
                    vAñoEjercicio = vAñoActual
                End While
                'MsgBox("Ya Existe registro del " & vAñoActual.ToString)
            Else
                ' =========================================================================
                ' 🎯 RADAR DE CULTURA NATIVA DE WINDOWS (Inmune a bases de datos vacías)
                ' =========================================================================
                ' Capturamos el idioma real del Windows del usuario (ej: "de", "fr", "en", "es")
                Dim idiomaSistema As String = System.Globalization.CultureInfo.CurrentUICulture.TwoLetterISOLanguageName.ToLower()

                ' Forzamos a la CPU a trabajar bajo la cultura del sistema operativo del cliente
                Dim culturaNativa As New System.Globalization.CultureInfo(idiomaSistema)
                System.Threading.Thread.CurrentThread.CurrentUICulture = culturaNativa
                System.Threading.Thread.CurrentThread.CurrentCulture = culturaNativa

                ' 🎯 REPARADO: Asignación directa y global sin usar objetos locales cruzados
                My.Resources.Culture = culturaNativa

                ' 1. Primer aviso dócil unificado (Traducido automáticamente al idioma de Windows)
                ' Nota: Si tu resManager lee de los recursos globales, puedes usar My.Resources.NombreClave directamente,
                ' o usar tu resManager local que ahora heredará automáticamente la cultura del hilo (Thread).
                Dim txtMensaje1 As String = resManager.GetString("NoExistenRegistros") & " " & vAñoActual.ToString() & ", " & resManager.GetString("SeCrearaEjercicio")
                Dim txtTituloApp As String = If(resManager.GetString("AppDisplayName"), "ContaHogar 3.0 Premium")

                MsgBox(txtMensaje1, MsgBoxStyle.Information, txtTituloApp)

                drMdb1.Close()

                ' 2. Diseñamos la estructura limpia para ejercicios usando el comodín '?'
                tipoSql = "INSERT INTO ejercicios (EjercicioEJE) VALUES (?)"
                cmdMdb1cr.CommandText = tipoSql

                ' 3. Limpiamos parámetros e inyectamos el año como un número entero puro
                cmdMdb1cr.Parameters.Clear()
                cmdMdb1cr.Parameters.AddWithValue("@EjercicioEJE", CInt(vAñoActual))
                cmdMdb1cr.CommandText = tipoSql

                Try
                    cmdMdb1cr.ExecuteNonQuery()
                    vAñoEjercicio = vAñoActual

                    ' 4. Aviso de éxito unificado
                    Dim txtMensajeExito As String = resManager.GetString("Ejercicio") & " " & vAñoActual.ToString() & " " & resManager.GetString("CreadoCorrectamente")
                    MsgBox(txtMensajeExito, MsgBoxStyle.Information, txtTituloApp)

                Catch ex As Exception
                    ' 5. Parachoques de errores fatales localizado
                    Dim txtError As String = resManager.GetString("ErrorAlCrearEjercicio") & " " & vAñoActual.ToString()
                    MsgBox(txtError, MsgBoxStyle.Critical, txtTituloApp)
                    MsgBox(ex.ToString(), MsgBoxStyle.Critical, "SQL Debug")
                End Try
            End If
            drMdb1.Close()
        Catch ex As Exception
            MsgBox(resManager.GetString("ErrorAlBuscarEjercicio") & " " & vAñoActual.ToString)
            MsgBox(ex.ToString)
            Return
        End Try

        vMoneda = My.Settings.Moneda

        ' Congelamos el redibujado
        Me.SuspendLayout()
        Me.BarraDeEstado.SuspendLayout()

        ' Alineamos a la derecha el día y la hora, y mostramos el día actual
        TsLabelDia.Alignment = ToolStripItemAlignment.Right
        TsLabelHora.Alignment = ToolStripItemAlignment.Right
        TsLabelDia.Text = DateTime.Today.ToString("d")
        Dim loTimer As New Windows.Forms.Timer With {
               .Interval = 1000
                }
        AddHandler loTimer.Tick, AddressOf IP_Timer
        loTimer.Start()

        ' Forzamos el cálculo de medidas antes de mostrar nada
        Me.BarraDeEstado.ResumeLayout(False)
        Me.BarraDeEstado.PerformLayout()
        Me.ResumeLayout(True)

        'Iniciar los Saldos Iniciales del Ejercicio
        IniciarSaldosIniciales(vAñoEjercicio)

        ' Mostramos el mensaje de "En Espera..." en la barra de estado mientras se carga todo
        If vAviso = True Then
            Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("Aviso") & ": " & resManager.GetString("NoHayDatosHistoricos")
        Else
            Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
        End If

        ' =========================================================================
        ' 🌟 PROCESADOR AUTOMÁTICO DE TRANSACCIONES PERIÓDICAS (Nueva Era)
        ' =========================================================================
        cmdMdb1cr.Parameters.Clear()

        ' 1. Aseguramos que la fecha de hoy sea un objeto Date cronológico puro sin horas
        Dim dHoy As Date = DateTime.Today
        If vfechaHoy.Year > 1 Then
            dHoy = vfechaHoy.Date
        End If

        ' 2. Creamos una lista volátil en la RAM para recolectar los registros a procesar
        ' Esto evita mantener el DataReader abierto mientras hacemos INSERT/DELETE en la misma tabla
        Dim listaAsientosAProcesar As New List(Of Dictionary(Of String, Object))()

        cmdMdb1cr.CommandText = "SELECT apuper.CodigoAPP, apuper.FechaAPP, apuper.ConceptoAPP, apuper.DescripcionAPP, apuper.ImporteAPP, apuper.NotasAPP, apuper.CuentaAPP FROM apuper ORDER BY apuper.FechaAPP ASC"

        Try
            Using drMdb1 As OleDbDataReader = cmdMdb1cr.ExecuteReader()
                While drMdb1.Read()
                    Dim fechaAsiento As Date = Convert.ToDateTime(drMdb1("FechaAPP"))

                    ' 🚀 FILTRO CRONOLÓGICO SEGURO: Si la fecha del apunte periódico es hoy o anterior
                    If fechaAsiento.Date <= dHoy.Date Then
                        Dim registro As New Dictionary(Of String, Object)()
                        registro("CodigoAPP") = drMdb1("CodigoAPP")
                        registro("FechaAPP") = fechaAsiento.Date
                        registro("ConceptoAPP") = drMdb1("ConceptoAPP") ' ID Numérico Entero largo
                        registro("DescripcionAPP") = drMdb1("DescripcionAPP").ToString()
                        registro("ImporteAPP") = drMdb1("ImporteAPP").ToString()
                        registro("NotasAPP") = drMdb1("NotasAPP").ToString()
                        registro("CuentaAPP") = drMdb1("CuentaAPP").ToString()

                        listaAsientosAProcesar.Add(registro)
                    End If
                End While
            End Using
        Catch ex As Exception
            MsgBox(resManager.GetString("ErrorEscanearPeriodicos") & ": " & ex.Message, MsgBoxStyle.Critical)
        End Try

        Dim huboApunteEjercicioAnterior As Boolean = False

        For Each asu In listaAsientosAProcesar
            Dim vCodigo As Integer = Convert.ToInt32(asu("CodigoAPP"))
            Dim vDate1 As Date = CDate(asu("FechaAPP"))
            Dim idConcepto As Integer = Convert.ToInt32(asu("ConceptoAPP"))
            Dim vDescripcion As String = ApostrofePorAcentoAgudo(asu("DescripcionAPP").ToString())
            Dim vImporte As String = asu("ImporteAPP").ToString()
            Dim vNotas As String = asu("NotasAPP").ToString()
            Dim vCuenta As String = asu("CuentaAPP").ToString()

            ' 1. Averiguamos el nombre corto legible del concepto ANTES de preguntar
            Dim nombreCortoConcepto As String = "CONCEPTO"
            Using con As New OleDbConnection(conexion1.ConnectionString)
                Using cmd As New OleDbCommand("SELECT CodigoCON FROM conceptos WHERE IdConceptoCON = ?", con)
                    cmd.Parameters.Add("@id", OleDbType.Integer).Value = idConcepto
                    Try
                        con.Open()
                        Dim r = cmd.ExecuteScalar()
                        If r IsNot Nothing Then nombreCortoConcepto = r.ToString().Trim().ToUpper()
                    Catch
                    End Try
                End Using
            End Using

            ' 2. Traducción elástica para mostrar el resumen al usuario
            Dim nombreCortoConGuion As String = nombreCortoConcepto.Replace(" ", "_").Trim().ToUpper()
            Dim codigoTraducidoMsg As String = resManager.GetString(nombreCortoConcepto)
            If String.IsNullOrEmpty(codigoTraducidoMsg) Then codigoTraducidoMsg = resManager.GetString(nombreCortoConGuion)
            If String.IsNullOrEmpty(codigoTraducidoMsg) Then codigoTraducidoMsg = nombreCortoConcepto.Replace("_", " ")

            Dim descTraducidaMsg As String = resManager.GetString(vDescripcion.ToUpper().Replace(" ", "_"))
            If String.IsNullOrEmpty(descTraducidaMsg) Then descTraducidaMsg = resManager.GetString("Desc_" & nombreCortoConGuion)
            If String.IsNullOrEmpty(descTraducidaMsg) Then descTraducidaMsg = vDescripcion

            Dim importeFormateado As String = ConvertirDecimalSeguro(vImporte).ToString("N2") & " " & vMoneda

            ' 3. Pregunta de confirmación estilo captura (con soporte multiidioma)
            Dim preguntaImportar As String = resManager.GetString("PreguntaImportarPeriodico")
            If String.IsNullOrEmpty(preguntaImportar) Then
                preguntaImportar = "¿Desea importar a la Base de datos el siguiente apunte?:"
            End If

            Dim tituloImportar As String = resManager.GetString("TituloImportarPeriodico")
            If String.IsNullOrEmpty(tituloImportar) Then
                tituloImportar = "Importación de Apuntes Periódicos"
            End If

            Dim msgConfirmacion As String = preguntaImportar & ": " & vbNewLine & vbNewLine &
                                            vDate1.ToShortDateString() & "      " &
                                            codigoTraducidoMsg.ToUpper() & " - " & descTraducidaMsg & "      " &
                                            importeFormateado

            Dim respuesta As DialogResult = MessageBox.Show(msgConfirmacion, tituloImportar, MessageBoxButtons.YesNo, MessageBoxIcon.Question)

            ' 4. SOLO si el usuario pulsa SÍ, insertamos en apuntes y borramos de apuper
            If respuesta = DialogResult.Yes Then
                vAñadirSql = "INSERT INTO apuntes (FechaAPU, ConceptoAPU, DescripcionAPU, ImporteAPU, EjercicioAPU, NotasAPU, CuentaAPU) VALUES (?, ?, ?, ?, ?, ?, ?)"
                cmdMdb1cr.CommandText = vAñadirSql
                cmdMdb1cr.Parameters.Clear()

                cmdMdb1cr.Parameters.AddWithValue("@FechaAPU", vDate1.Date)
                cmdMdb1cr.Parameters.AddWithValue("@ConceptoAPU", idConcepto)
                cmdMdb1cr.Parameters.AddWithValue("@DescripcionAPU", vDescripcion.Trim())

                Dim paramImp As OleDb.OleDbParameter = cmdMdb1cr.Parameters.Add("@ImporteAPU", OleDb.OleDbType.Currency)
                paramImp.Value = Math.Round(ConvertirDecimalSeguro(vImporte), 2)

                ' 🎯 Guardamos siempre el año real de la fecha del apunte
                cmdMdb1cr.Parameters.AddWithValue("@EjercicioAPU", vDate1.Year)
                cmdMdb1cr.Parameters.AddWithValue("@NotasAPU", vNotas.Trim())
                cmdMdb1cr.Parameters.AddWithValue("@CuentaAPU", vCuenta.Trim())

                Try
                    cmdMdb1cr.ExecuteNonQuery()

                    ' Marcamos si el apunte pertenecía a un ejercicio anterior al activo
                    If vDate1.Year < CInt(vAñoEjercicio) Then
                        huboApunteEjercicioAnterior = True
                    End If

                    ' Extirpación del vencimiento ya procesado en apuper
                    cmdMdb1cr.CommandText = "DELETE FROM apuper WHERE CodigoAPP = ?"
                    cmdMdb1cr.Parameters.Clear()
                    cmdMdb1cr.Parameters.Add("@cod", OleDbType.Integer).Value = vCodigo
                    cmdMdb1cr.ExecuteNonQuery()

                Catch ex As Exception
                    MsgBox(resManager.GetString("ErrorApuntePeriodico") & ": " & ex.Message, MsgBoxStyle.Critical)
                End Try
            End If
        Next

        ' 🔔 Aviso único al terminar el bucle si se incorporó algún movimiento de un ejercicio anterior
        If huboApunteEjercicioAnterior Then
            Dim msgAvisoSaldo As String = resManager.GetString("AvisoSaldoEjercicioAnterior")
            If String.IsNullOrEmpty(msgAvisoSaldo) Then
                msgAvisoSaldo = "Se han incorporado apuntes correspondientes a un ejercicio anterior." & vbNewLine &
                                "Recuerde revisar o actualizar los saldos iniciales del ejercicio actual si es necesario." & vbNewLine &
                                "Puede hacerlo saliendo y volviendo a entrar al programa."
            End If
            MessageBox.Show(msgAvisoSaldo, resManager.GetString("Aviso"), MessageBoxButtons.OK, MessageBoxIcon.Information)
        End If
        ActualizarTextosFormulario(Me)
        RefrescarMenus()

        ' En lugar de Me.Size, oblígalo redefiniendo los límites nativos:
        Me.SetBounds(x, y, vWidth, vHeigth)

        ' Verificar duplicados de Id en cuentas
        VerificarDuplicadosEnCuentas()

        If vEsVersionDemoSoftonic = True Then
            LblNotificacion.Visible = True
            LblNotificacion.Text = rmse.GetString("MsgSoftonic")
            BtnStore.Visible = True
        Else
            LblNotificacion.Visible = False
            BtnStore.Visible = False
        End If
    End Sub

    Private Sub IP_Timer(ByVal sender As Object, ByVal e As EventArgs)
        Dim lFechaHora As Date = Date.Now
        Dim lsHora As String = lFechaHora.ToLongTimeString()
        Me.TsLabelHora.Text = lsHora
    End Sub

    Private Sub BtnApuntesContables_Click(sender As Object, e As EventArgs) Handles BtnApuntesContables.Click
        VerApuntesToolStripMenuItem.PerformClick()
    End Sub

    Private Sub VerApuntesToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles VerApuntesToolStripMenuItem.Click
        ' 1. Cambiar el texto de la barra de estado
        TsLabelFormulario.Text = rmse.GetString("VerApuntesToolStripMenuItem.Text")
        ' 2. Controlar la instancia física del formulario de forma tradicional
        If ((frmApuntesContables Is Nothing) OrElse (Not frmApuntesContables.IsHandleCreated)) Then
            frmApuntesContables = New ApuntesContables
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmApuntesContables)
        ' 4. Configurar el posicionamiento manual obligatorio
        frmApuntesContables.StartPosition = FormStartPosition.Manual
        ' 5. Calcular las coordenadas definitivas con tu ajuste de +10
        Dim posX As Integer = Me.Left + (Me.Width - frmApuntesContables.Width) \ 2
        Dim posY As Integer = Me.Top + 10
        If posX < 0 Then posX = 0
        ' 6. Fijar la ubicación calculada y abrir la ventana
        frmApuntesContables.Location = New System.Drawing.Point(posX, posY)
        frmApuntesContables.ShowDialog()
        ' 7. Destrucción explícita al cerrar
        frmApuntesContables.Dispose()
        ' 8. IMPORTANTE: Limpiar la variable manual para evitar el error de objeto destruido
        frmApuntesContables = Nothing
        ' 9. Restaurar el texto de espera de la barra
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub BtnApuntesPeriodicos_Click(sender As Object, e As EventArgs) Handles BtnApuntesPeriodicos.Click
        ApuntesPeriodicosToolStripMenuItem.PerformClick()
    End Sub

    Private Sub ApuntesPeriodicosToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ApuntesPeriodicosToolStripMenuItem.Click
        TsLabelFormulario.Text = rmse.GetString("ApuntesPeriodicosToolStripMenuItem.Text")
        ' Comprobamos si existe un identificador asociado.
        If ((frmApuntesPeriodicos Is Nothing) OrElse (Not frmApuntesPeriodicos.IsHandleCreated)) Then
            frmApuntesPeriodicos = New ApuntesPeriodicos
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmApuntesPeriodicos)
        ' 4. Configurar el posicionamiento manual obligatorio
        frmApuntesPeriodicos.StartPosition = FormStartPosition.Manual
        ' 5. Calcular las coordenadas definitivas con tu ajuste de +10
        Dim posX As Integer = Me.Left + (Me.Width - frmApuntesPeriodicos.Width) \ 2
        Dim posY As Integer = Me.Top + 10
        If posX < 0 Then posX = 0
        ' 6. Fijar la ubicación calculada y abrir la ventana
        frmApuntesPeriodicos.Location = New System.Drawing.Point(posX, posY)

        ' Llamamos al formulario de manera NO modal.
        frmApuntesPeriodicos.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmApuntesPeriodicos.Dispose()
        ' 8. IMPORTANTE: Limpiar la variable manual para evitar el error de objeto destruido
        frmApuntesPeriodicos = Nothing
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub BtnConceptos_Click(sender As Object, e As EventArgs) Handles BtnConceptos.Click
        ConceptosContablesToolStripMenuItem.PerformClick()
    End Sub

    Private Sub ConceptosContablesToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ConceptosContablesToolStripMenuItem.Click
        ' 1. Cambiar el texto de la barra de estado
        TsLabelFormulario.Text = rmse.GetString("ConceptosContablesToolStripMenuItem.Text")
        ' 2. Controlar la instancia física del formulario de forma tradicional
        If ((frmConceptosContables Is Nothing) OrElse (Not frmConceptosContables.IsHandleCreated)) Then
            frmConceptosContables = New ConceptosContables
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmConceptosContables)
        ' 4. Configurar el posicionamiento manual obligatorio
        frmConceptosContables.StartPosition = FormStartPosition.Manual
        ' 5. Calcular las coordenadas definitivas con tu ajuste de +10
        Dim posX As Integer = Me.Left + (Me.Width - frmConceptosContables.Width) \ 2
        Dim posY As Integer = Me.Top + 10
        If posX < 0 Then posX = 0
        ' 6. Fijar la ubicación calculada y abrir la ventana
        frmConceptosContables.Location = New System.Drawing.Point(posX, posY)
        frmConceptosContables.ShowDialog()
        ' 7. Destrucción explícita al cerrar
        frmConceptosContables.Dispose()
        ' 8. IMPORTANTE: Limpiar la variable manual para evitar el error de objeto destruido
        frmConceptosContables = Nothing
        ' 9. Restaurar el texto de espera de la barra
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub BtnCuentasBancarias_Click(sender As Object, e As EventArgs) Handles BtnCuentasBancarias.Click
        CuentasToolStripMenuItem.PerformClick()
    End Sub

    Private Sub CuentasToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles CuentasToolStripMenuItem.Click
        ' 1. Cambiar el texto de la barra de estado
        TsLabelFormulario.Text = rmse.GetString("CuentasToolStripMenuItem.Text")
        ' 2. Controlar la instancia física del formulario de forma tradicional
        If ((frmCuentasBancarias Is Nothing) OrElse (Not frmCuentasBancarias.IsHandleCreated)) Then
            frmCuentasBancarias = New CuentasBancarias
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmCuentasBancarias)
        ' 4. Configurar el posicionamiento manual obligatorio
        frmCuentasBancarias.StartPosition = FormStartPosition.Manual
        ' 5. Calcular las coordenadas definitivas con tu ajuste de +10
        Dim posX As Integer = Me.Left + (Me.Width - frmCuentasBancarias.Width) \ 2
        Dim posY As Integer = Me.Top + 10
        If posX < 0 Then posX = 0
        ' 6. Fijar la ubicación calculada y abrir la ventana
        frmCuentasBancarias.Location = New System.Drawing.Point(posX, posY)
        frmCuentasBancarias.ShowDialog()
        ' 7. Destrucción explícita al cerrar
        frmCuentasBancarias.Dispose()
        ' 8. IMPORTANTE: Limpiar la variable manual para evitar el error de objeto destruido
        frmCuentasBancarias = Nothing
        ' 9. Restaurar el texto de espera de la barra
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub BtnTipoCuentas_Click(sender As Object, e As EventArgs) Handles BtnTipoCuentas.Click
        TiposDeCuentasToolStripMenuItem.PerformClick()
    End Sub

    Private Sub TiposDeCuentasToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles TiposDeCuentasToolStripMenuItem.Click
        ' 1. Cambiar el texto de la barra de estado
        TsLabelFormulario.Text = rmse.GetString("TiposDeCuentasToolStripMenuItem.Text")
        ' 2. Controlar la instancia física del formulario de forma tradicional
        If ((frmTipoCuentaBancaria Is Nothing) OrElse (Not frmTipoCuentaBancaria.IsHandleCreated)) Then
            frmTipoCuentaBancaria = New TipoCuentaBancaria
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmTipoCuentaBancaria)
        ' 4. Configurar el posicionamiento manual obligatorio
        frmTipoCuentaBancaria.StartPosition = FormStartPosition.Manual
        ' 5. Calcular las coordenadas definitivas con tu ajuste de +10
        Dim posX As Integer = Me.Left + (Me.Width - frmTipoCuentaBancaria.Width) \ 2
        Dim posY As Integer = Me.Top + 10
        If posX < 0 Then posX = 0
        ' 6. Fijar la ubicación calculada y abrir la ventana
        frmTipoCuentaBancaria.Location = New System.Drawing.Point(posX, posY)
        frmTipoCuentaBancaria.ShowDialog()
        ' 7. Destrucción explícita al cerrar
        frmTipoCuentaBancaria.Dispose()
        ' 8. IMPORTANTE: Limpiar la variable manual para evitar el error de objeto destruido
        frmTipoCuentaBancaria = Nothing
        ' 9. Restaurar el texto de espera de la barra
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub BtnPresupuestos_Click(sender As Object, e As EventArgs) Handles BtnPresupuestos.Click
        IntroducirDaToolStripMenuItem.PerformClick()
    End Sub

    Private Sub IntroducirDaToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles IntroducirDaToolStripMenuItem.Click
        ' 1. Cambiar el texto de la barra de estado
        TsLabelFormulario.Text = rmse.GetString("IntroducirDaToolStripMenuItem.Text")
        ' 2. Controlar la instancia física del formulario de forma tradicional
        If ((frmIntroPresupuestos Is Nothing) OrElse (Not frmIntroPresupuestos.IsHandleCreated)) Then
            frmIntroPresupuestos = New IntroPresupuestos
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmIntroPresupuestos)
        ' 4. Configurar el posicionamiento manual obligatorio
        frmIntroPresupuestos.StartPosition = FormStartPosition.Manual
        ' 5. Calcular las coordenadas definitivas con tu ajuste de +10
        Dim posX As Integer = Me.Left + (Me.Width - frmIntroPresupuestos.Width) \ 2
        Dim posY As Integer = Me.Top + 10
        If posX < 0 Then posX = 0
        ' 6. Fijar la ubicación calculada y abrir la ventana
        frmIntroPresupuestos.Location = New System.Drawing.Point(posX, posY)
        frmIntroPresupuestos.ShowDialog()
        ' 7. Destrucción explícita al cerrar
        frmIntroPresupuestos.Dispose()
        ' 8. IMPORTANTE: Limpiar la variable manual para evitar el error de objeto destruido
        frmIntroPresupuestos = Nothing
        ' 9. Restaurar el texto de espera de la barra
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub BtnDesviacionPresupuestos_Click(sender As Object, e As EventArgs) Handles BtnDesviacionPresupuestos.Click
        VerDesviaciónPresupuestosToolStripMenuItem.PerformClick()
    End Sub

    Private Sub VerDesviaciónPresupuestosToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles VerDesviaciónPresupuestosToolStripMenuItem.Click
        ' 1. Cambiar el texto de la barra de estado
        TsLabelFormulario.Text = rmse.GetString("VerDesviaciónPresupuestosToolStripMenuItem.Text")
        ' 2. Controlar la instancia física del formulario de forma tradicional
        If ((frmPresupuestos Is Nothing) OrElse (Not frmPresupuestos.IsHandleCreated)) Then
            frmPresupuestos = New Presupuestos
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmPresupuestos)
        ' 4. Configurar el posicionamiento manual obligatorio
        frmPresupuestos.StartPosition = FormStartPosition.Manual
        ' 5. Calcular las coordenadas definitivas con tu ajuste de +10
        Dim posX As Integer = Me.Left + (Me.Width - frmPresupuestos.Width) \ 2
        Dim posY As Integer = Me.Top + 10
        If posX < 0 Then posX = 0
        ' 6. Fijar la ubicación calculada y abrir la ventana
        frmPresupuestos.Location = New System.Drawing.Point(posX, posY)
        frmPresupuestos.ShowDialog()
        ' 7. Destrucción explícita al cerrar
        frmPresupuestos.Dispose()
        ' 8. IMPORTANTE: Limpiar la variable manual para evitar el error de objeto destruido
        frmPresupuestos = Nothing
        ' 9. Restaurar el texto de espera de la barra
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    '*********************************************************************************
    ' Informes Ordenados de Apuntes Contables
    Private Sub OrdenadoPorFechasToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles OrdenadoPorFechasToolStripMenuItem.Click
        vTituloInforme = rmse.GetString("ListadoApuntesOrdenadoFechas") '1
        TsLabelFormulario.Text = rmse.GetString("ListadoApuntesOrdenadoFechas")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vOrdenadoPorFechasAPU = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vOrdenadoPorFechasAPU = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub OrdenadoPorConceptosToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles OrdenadoPorConceptosToolStripMenuItem.Click
        vTituloInforme = rmse.GetString("ListadoApuntesOrdenadoConceptos") '2
        TsLabelFormulario.Text = rmse.GetString("ListadoApuntesOrdenadoConceptos")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vOrdenadoPorConceptosAPU = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vOrdenadoPorConceptosAPU = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub OrdenadoPorImportesToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles OrdenadoPorImportesToolStripMenuItem.Click
        vTituloInforme = rmse.GetString("ListadoApuntesOrdenadoImportes") '3
        TsLabelFormulario.Text = rmse.GetString("ListadoApuntesOrdenadoImportes")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vOrdenadoPorImportesAPU = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vOrdenadoPorImportesAPU = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub OrdenadoPorDescripciónToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles OrdenadoPorDescripciónToolStripMenuItem.Click
        vTituloInforme = rmse.GetString("ListadoApuntesOrdenadoDescripcion") '3
        TsLabelFormulario.Text = rmse.GetString("ListadoApuntesOrdenadoDescripcion")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vOrdenadoPorDescripcionAPU = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vOrdenadoPorDescripcionAPU = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub OrdenadoPorNotasToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles OrdenadoPorNotasToolStripMenuItem.Click
        vTituloInforme = rmse.GetString("ListadoApuntesOrdenadoNotas") '3
        TsLabelFormulario.Text = rmse.GetString("ListadoApuntesOrdenadoNotas")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vOrdenadoPorNotasAPU = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vOrdenadoPorNotasAPU = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloIngresosOrdenadoPorFechasToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles SoloIngresosOrdenadoPorFechasToolStripMenuItem.Click
        vTituloInforme = rmse.GetString("ListadoApuntesSoloIngresosFechas") '4
        TsLabelFormulario.Text = rmse.GetString("ListadoApuntesSoloIngresosFechas")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloIngresosAPU = 1
        vOrdenadoPorFechasAPU = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloIngresosAPU = 0
        vOrdenadoPorFechasAPU = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloIngresosOrdenadoPorConceptosToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles SoloIngresosOrdenadoPorConceptosToolStripMenuItem.Click
        vTituloInforme = rmse.GetString("ListadoApuntesSoloIngresosConceptos") '5
        TsLabelFormulario.Text = rmse.GetString("ListadoApuntesSoloIngresosConceptos")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloIngresosAPU = 1
        vOrdenadoPorConceptosAPU = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloIngresosAPU = 0
        vOrdenadoPorConceptosAPU = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloIngresosOrdenadoPorImportesToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles SoloIngresosOrdenadoPorImportesToolStripMenuItem.Click
        vTituloInforme = rmse.GetString("ListadoApuntesSoloIngresosImportes") '6
        TsLabelFormulario.Text = rmse.GetString("ListadoApuntesSoloIngresosImportes")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloIngresosAPU = 1
        vOrdenadoPorImportesAPU = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloIngresosAPU = 0
        vOrdenadoPorImportesAPU = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloIngresosOrdenadoPorDescripciónToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles SoloIngresosOrdenadoPorDescripciónToolStripMenuItem.Click
        vTituloInforme = rmse.GetString("ListadoApuntesSoloIngresosDescripcion") '6
        TsLabelFormulario.Text = rmse.GetString("ListadoApuntesSoloIngresosDescripcion")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloIngresosAPU = 1
        vOrdenadoPorDescripcionAPU = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloIngresosAPU = 0
        vOrdenadoPorDescripcionAPU = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloIngresosOrdenadoPorNotasToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles SoloIngresosOrdenadoPorNotasToolStripMenuItem.Click
        vTituloInforme = rmse.GetString("ListadoApuntesSoloIngresosNotas") '6
        TsLabelFormulario.Text = rmse.GetString("ListadoApuntesSoloIngresosNotas")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloIngresosAPU = 1
        vOrdenadoPorNotasAPU = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloIngresosAPU = 0
        vOrdenadoPorNotasAPU = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloGastosOrdenadoPorFechasToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles SoloGastosOrdenadoPorFechasToolStripMenuItem.Click
        vTituloInforme = rmse.GetString("ListadoApuntesSoloGastosFechas") '7
        TsLabelFormulario.Text = rmse.GetString("ListadoApuntesSoloGastosFechas")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloGastosAPU = 1
        vOrdenadoPorFechasAPU = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloIngresosAPU = 0
        vOrdenadoPorFechasAPU = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloGastosOrdenadoPorConceptosToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles SoloGastosOrdenadoPorConceptosToolStripMenuItem.Click
        vTituloInforme = rmse.GetString("ListadoApuntesSoloGastosConceptos")  '8
        TsLabelFormulario.Text = rmse.GetString("ListadoApuntesSoloGastosConceptos")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloGastosAPU = 1
        vOrdenadoPorConceptosAPU = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloIngresosAPU = 0
        vOrdenadoPorConceptosAPU = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloGastosOrdenadoPorImportesToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles SoloGastosOrdenadoPorImportesToolStripMenuItem.Click
        vTituloInforme = rmse.GetString("ListadoApuntesSoloGastosImportes") '9
        TsLabelFormulario.Text = rmse.GetString("ListadoApuntesSoloGastosImportes")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloGastosAPU = 1
        vOrdenadoPorImportesAPU = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloIngresosAPU = 0
        vOrdenadoPorImportesAPU = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloGastosOrdenadoPorDescripciónToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles SoloGastosOrdenadoPorDescripciónToolStripMenuItem.Click
        vTituloInforme = rmse.GetString("ListadoApuntesSoloGastosDescripcion") '9
        TsLabelFormulario.Text = rmse.GetString("ListadoApuntesSoloGastosDescripcion")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloGastosAPU = 1
        vOrdenadoPorDescripcionAPU = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloIngresosAPU = 0
        vOrdenadoPorDescripcionAPU = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloGastosOrdenadoPorNotasToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles SoloGastosOrdenadoPorNotasToolStripMenuItem.Click
        vTituloInforme = rmse.GetString("ListadoApuntesSoloGastosNotas") '9
        TsLabelFormulario.Text = rmse.GetString("ListadoApuntesSoloGastosNotas")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloGastosAPU = 1
        vOrdenadoPorNotasAPU = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloIngresosAPU = 0
        vOrdenadoPorNotasAPU = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    '******************************************************************************************
    ' Informes Ordenados de Apuntes Periódicos
    Private Sub OrdenadoPorFechasToolStripMenuItem1_Click(sender As Object, e As EventArgs) Handles OrdenadoPorFechasToolStripMenuItem1.Click
        vTituloInforme = rmse.GetString("ListadoPeriodicosFechas") '10
        TsLabelFormulario.Text = rmse.GetString("ListadoPeriodicosFechas")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vOrdenadoPorFechasAPP = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vOrdenadoPorFechasAPP = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub OrdenadoPorConceptosToolStripMenuItem1_Click(sender As Object, e As EventArgs) Handles OrdenadoPorConceptosToolStripMenuItem1.Click
        vTituloInforme = rmse.GetString("ListadoPeriodicosConceptos") '11
        TsLabelFormulario.Text = rmse.GetString("ListadoPeriodicosConceptos")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vOrdenadoPorConceptosAPP = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vOrdenadoPorConceptosAPP = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub OrdenadoPorImportesToolStripMenuItem1_Click(sender As Object, e As EventArgs) Handles OrdenadoPorImportesToolStripMenuItem1.Click
        vTituloInforme = rmse.GetString("ListadoPeriodicosImportes") '12
        TsLabelFormulario.Text = rmse.GetString("ListadoPeriodicosImportes")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vOrdenadoPorImportesAPP = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vOrdenadoPorImportesAPP = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub OrdenadoPorDescripciónToolStripMenuItem1_Click(sender As Object, e As EventArgs) Handles OrdenadoPorDescripciónToolStripMenuItem1.Click
        vTituloInforme = rmse.GetString("ListadoPeriodicosDescripcion") '12
        TsLabelFormulario.Text = rmse.GetString("ListadoPeriodicosDescripcion")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vOrdenadoPorDescripcionAPP = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vOrdenadoPorDescripcionAPP = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub OrdenadoPorNotasToolStripMenuItem1_Click(sender As Object, e As EventArgs) Handles OrdenadoPorNotasToolStripMenuItem1.Click
        vTituloInforme = rmse.GetString("ListadoPeriodicosNotas") '12
        TsLabelFormulario.Text = rmse.GetString("ListadoPeriodicosNotas")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vOrdenadoPorNotasAPP = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vOrdenadoPorNotasAPP = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloIngresosOrdenadoPorFechasToolStripMenuItem1_Click(sender As Object, e As EventArgs) Handles SoloIngresosOrdenadoPorFechasToolStripMenuItem1.Click
        vTituloInforme = rmse.GetString("ListadoPeriodicosSoloIngresosFechas") '13
        TsLabelFormulario.Text = rmse.GetString("ListadoPeriodicosSoloIngresosFechas")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloIngresosAPP = 1
        vOrdenadoPorFechasAPP = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloIngresosAPP = 0
        vOrdenadoPorFechasAPP = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloIngresosOrdenadoPorConceptosToolStripMenuItem1_Click(sender As Object, e As EventArgs) Handles SoloIngresosOrdenadoPorConceptosToolStripMenuItem1.Click
        vTituloInforme = rmse.GetString("ListadoPeriodicosSoloIngresosConceptos") '14
        TsLabelFormulario.Text = rmse.GetString("ListadoPeriodicosSoloIngresosConceptos")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloIngresosAPP = 1
        vOrdenadoPorConceptosAPP = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloIngresosAPP = 0
        vOrdenadoPorConceptosAPP = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloIngresosOrdenadoPorImportesToolStripMenuItem1_Click(sender As Object, e As EventArgs) Handles SoloIngresosOrdenadoPorImportesToolStripMenuItem1.Click
        vTituloInforme = rmse.GetString("ListadoPeriodicosSoloIngresosImportes") '15
        TsLabelFormulario.Text = rmse.GetString("ListadoPeriodicosSoloIngresosImportes")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloIngresosAPP = 1
        vOrdenadoPorImportesAPP = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloIngresosAPP = 0
        vOrdenadoPorImportesAPP = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloIngresosOrdenadoPorDescripciónToolStripMenuItem1_Click(sender As Object, e As EventArgs) Handles SoloIngresosOrdenadoPorDescripciónToolStripMenuItem1.Click
        vTituloInforme = rmse.GetString("ListadoPeriodicosSoloIngresosDescripcion") '15
        TsLabelFormulario.Text = rmse.GetString("ListadoPeriodicosSoloIngresosDescripcion")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloIngresosAPP = 1
        vOrdenadoPorDescripcionAPP = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloIngresosAPP = 0
        vOrdenadoPorDescripcionAPP = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloIngresosOrdenadoPorNotasToolStripMenuItem1_Click(sender As Object, e As EventArgs) Handles SoloIngresosOrdenadoPorNotasToolStripMenuItem1.Click
        vTituloInforme = rmse.GetString("ListadoPeriodicosSoloIngresosNotas") '15
        TsLabelFormulario.Text = rmse.GetString("ListadoPeriodicosSoloIngresosNotas")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloIngresosAPP = 1
        vOrdenadoPorNotasAPP = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloIngresosAPP = 0
        vOrdenadoPorNotasAPP = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloGastosOrdenadoPorFechasToolStripMenuItem1_Click(sender As Object, e As EventArgs) Handles SoloGastosOrdenadoPorFechasToolStripMenuItem1.Click
        vTituloInforme = rmse.GetString("ListadoPeriodicosSoloGastosFechas")  '16
        TsLabelFormulario.Text = rmse.GetString("ListadoPeriodicosSoloGastosFechas")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloGastosAPP = 1
        vOrdenadoPorFechasAPP = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloIngresosAPP = 0
        vOrdenadoPorFechasAPP = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloGastosOrdenadoPorConceptosToolStripMenuItem1_Click(sender As Object, e As EventArgs) Handles SoloGastosOrdenadoPorConceptosToolStripMenuItem1.Click
        vTituloInforme = rmse.GetString("ListadoPeriodicosSoloGastosConceptos") '17
        TsLabelFormulario.Text = rmse.GetString("ListadoPeriodicosSoloGastosConceptos")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloGastosAPP = 1
        vOrdenadoPorConceptosAPP = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloIngresosAPP = 0
        vOrdenadoPorConceptosAPP = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloGastosOrdenadoPorImportesToolStripMenuItem1_Click(sender As Object, e As EventArgs) Handles SoloGastosOrdenadoPorImportesToolStripMenuItem1.Click
        vTituloInforme = rmse.GetString("ListadoPeriodicosSoloGastosImportes") '18
        TsLabelFormulario.Text = rmse.GetString("ListadoPeriodicosSoloGastosImportes")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloGastosAPP = 1
        vOrdenadoPorImportesAPP = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloIngresosAPP = 0
        vOrdenadoPorImportesAPP = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloGastosOrdenadoPorDescripciónToolStripMenuItem1_Click(sender As Object, e As EventArgs) Handles SoloGastosOrdenadoPorDescripciónToolStripMenuItem1.Click
        vTituloInforme = rmse.GetString("ListadoPeriodicosSoloGastosDescripcion") '18
        TsLabelFormulario.Text = rmse.GetString("ListadoPeriodicosSoloGastosDescripcion")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloGastosAPP = 1
        vOrdenadoPorDescripcionAPP = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloGastosAPP = 0
        vOrdenadoPorDescripcionAPP = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub SoloGastosOrdenadoPorNotasToolStripMenuItem1_Click(sender As Object, e As EventArgs) Handles SoloGastosOrdenadoPorNotasToolStripMenuItem1.Click
        vTituloInforme = rmse.GetString("ListadoPeriodicosSoloGastosNotas") '18
        TsLabelFormulario.Text = rmse.GetString("ListadoPeriodicosSoloGastosNotas")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionFechas Is Nothing) OrElse (Not frmSeleccionFechas.IsHandleCreated)) Then
            frmSeleccionFechas = New SeleccionFechas
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionFechas)
        ' Llamamos al formulario de manera modal.
        vSoloGastosAPP = 1
        vOrdenadoPorNotasAPP = 1
        frmSeleccionFechas.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionFechas.Dispose()
        vSoloGastosAPP = 0
        vOrdenadoPorNotasAPP = 0
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub GráficosDeIngresosPorConceptoToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles GráficosDeIngresosPorConceptoToolStripMenuItem.Click
        TsLabelFormulario.Text = rmse.GetString("GráficosDeIngresosPorConceptoToolStripMenuItem.Text")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionarDatosIngresos Is Nothing) OrElse (Not frmSeleccionarDatosIngresos.IsHandleCreated)) Then
            frmSeleccionarDatosIngresos = New SeleccionDatosIngresos
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionarDatosIngresos)
        ' Llamamos al formulario de manera modal.
        vGraficoSolo = "IngresosPorConcepto"
        frmSeleccionarDatosIngresos.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionarDatosIngresos.Dispose()
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub GráficosDeGastosPorConceptoToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles GráficosDeGastosPorConceptoToolStripMenuItem.Click
        TsLabelFormulario.Text = rmse.GetString("GráficosDeGastosPorConceptoToolStripMenuItem.Text")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionarDatosGastos Is Nothing) OrElse (Not frmSeleccionarDatosGastos.IsHandleCreated)) Then
            frmSeleccionarDatosGastos = New SeleccionDatosGastos
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionarDatosGastos)
        ' Llamamos al formulario de manera modal.
        vGraficoSolo = "GastosPorConcepto"
        frmSeleccionarDatosGastos.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionarDatosGastos.Dispose()
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub MnuEvolucionCuentas_Click(sender As Object, e As EventArgs) Handles MnuEvolucionCuentas.Click
        TsLabelFormulario.Text = rmse.GetString("MenuEvolucionCuentas.Text")
        ' Comprobamos si existe un identificador asociado.
        If ((frmFiltroEvolutivo Is Nothing) OrElse (Not frmFiltroEvolutivo.IsHandleCreated)) Then
            frmFiltroEvolutivo = New FiltroEvolutivo
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmFiltroEvolutivo)
        frmFiltroEvolutivo.TipoInforme = "CUENTAS" ' Le decimos a la ventana qué va a filtrar
        frmFiltroEvolutivo.ShowDialog()
    End Sub
    Private Sub MnuEvolucionConceptos_Click(sender As Object, e As EventArgs) Handles MnuEvolucionConceptos.Click
        TsLabelFormulario.Text = rmse.GetString("MenuEvolucionConceptos.Text")
        ' Comprobamos si existe un identificador asociado.
        If ((frmFiltroEvolutivo Is Nothing) OrElse (Not frmFiltroEvolutivo.IsHandleCreated)) Then
            frmFiltroEvolutivo = New FiltroEvolutivo
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmFiltroEvolutivo)
        frmFiltroEvolutivo.TipoInforme = "CONCEPTOS" ' Le decimos a la ventana qué va a filtrar
        frmFiltroEvolutivo.ShowDialog()
    End Sub


    Private Sub BtnCompactarBaseDatos_Click(sender As Object, e As EventArgs) Handles BtnCompactarBaseDatos.Click
        CompactarBaseDeDatosToolStripMenuItem.PerformClick()
    End Sub

    Private Sub CompactarBaseDeDatosToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles CompactarBaseDeDatosToolStripMenuItem.Click
        ' =========================================================================
        ' 🚀 REPARADO MODO MSIX: ELIMINADAS LAS RUTAS RÍGIDAS DE C:\
        ' =========================================================================
        ' Creamos el archivo temporal de compactación en la misma carpeta segura de Mis Documentos
        Dim carpetaDestinoSafe As String = IO.Path.GetDirectoryName(vRuta)
        Dim vCompactadaReal As String = IO.Path.Combine(carpetaDestinoSafe, "contahogarcompacted.mdb")

        ' Inicializamos el motor nativo de compactación de Microsoft Jet
        Dim jetEng As JRO.JetEngine
        jetEng = New JRO.JetEngine()

        ' Limpiamos cualquier rastro temporal anterior de forma dócil en la RAM
        If File.Exists(vCompactadaReal) Then
            Try : File.Delete(vCompactadaReal) : Catch : End Try
        End If

        Try
            ' 1. Cerramos la compuerta de la conexión principal para liberar el candado del archivo
            conexion1.Close()

            ' 2. 🚀 LA JUGADA MAESTRA: Compactamos en caliente el archivo del usuario activo (vRuta)
            jetEng.CompactDatabase("Provider=Microsoft.Jet.Oledb.4.0; Data Source=" & vRuta,
                                   "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & vCompactadaReal & ";Jet OLEDB:Engine Type=5")

            ' 3. Reemplazamos la base de datos oficial por la versión pulida y reducida
            File.Copy(vCompactadaReal, vRuta, True)

            ' 4. Volvemos a levantar el motor de datos relacional de inmediato para la RAM
            Conectarse("AccessMdb")

            MessageBox.Show(rmse.GetString("CompactacionOk"), rmse.GetString("Compactar"), MessageBoxButtons.OK, MessageBoxIcon.Information)

        Catch ex As Exception
            ' Cortafuegos de emergencia: si algo falla, intentamos reconectar para no dejar la pantalla colgada
            Try : Conectarse("AccessMdb") : Catch : End Try
            MsgBox(rmse.GetString("CompactarError") & ":  " & ex.Message, MsgBoxStyle.Critical, resManager.GetString("Error"))
        Finally
            ' Limpieza biológica final: trituramos el temporal contahogarcompacted del perfil
            If File.Exists(vCompactadaReal) Then
                Try : File.Delete(vCompactadaReal) : Catch : End Try
            End If
        End Try
    End Sub

    Private Sub BtnImportarContaHogar_Click(sender As Object, e As EventArgs) Handles BtnImportarContaHogar.Click
        ImportaAntiguoContahogarToolStripMenuItem.PerformClick()
    End Sub

    Private Sub ImportaAntiguoContahogarToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ImportaAntiguoContahogarToolStripMenuItem.Click
        TsLabelFormulario.Text = rmse.GetString("BtnImportarContaHogar.Text")

        Dim respuesta As MsgBoxResult = ConfirmarAccionTraducida(rmse.GetString("MsgImportar1"), rmse.GetString("ImportarContahogar"))
        If respuesta = vbYes Then
            TsLabelFormulario.Text = rmse.GetString("BtnImportarContaHogar.Text") & " " & resManager.GetString("EnCurso")
            ' =========================================================================
            ' 🚀 COMPRESIÓN COMPLETA: BACKUP AUTOMÁTICO A SACO (¡Inmune a Colisiones!)
            ' =========================================================================
            ' 1. Calculamos la ruta de la carpeta segura usando IO.Path.Combine nativo
            Dim carpetaBackupSegura As String = IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "ContaHogar_Backups")
            Try
                If Not Directory.Exists(carpetaBackupSegura) Then Directory.CreateDirectory(carpetaBackupSegura)
            Catch
                carpetaBackupSegura = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)
            End Try
            ' 2. Fabricamos el nombre cronológico simétrico y calculamos la ruta final
            Dim NombreBaseDatos As String = "ContaHogar3.0_PRE_MIGRACION_[" & Now.ToString("ddMMyyyy") & "]_[" & Now.ToString("HHmmss") & "].mdb"
            Dim DataBaseFile As String = vRuta
            Dim FileDestinoReal As String = IO.Path.Combine(carpetaBackupSegura, NombreBaseDatos)
            ' 3. 🚀 EJECUCIÓN DIRECTA EN CALIENTE: Copiamos la base de datos sin abrir ventanas
            Try
                If File.Exists(DataBaseFile) Then
                    FileCopy(DataBaseFile, FileDestinoReal)
                    ' Opcional: Puedes quitar este MessageBox si quieres que el backup sea 100% invisible
                    MessageBox.Show(rmse.GetString("MsgImportarCopiaPreventiva") & ": " & NombreBaseDatos, "BACKUP", MessageBoxButtons.OK, MessageBoxIcon.Information)
                End If
            Catch ex As Exception
                ' Cortafuegos silencioso para que un fallo en el backup nunca aborte la importación real
            End Try

            ' =========================================================================
            ' 🌟 FASE A RECTIFICADA: BUSCADOR INTELIGENTE COMPATIBLE CON MSIX
            ' =========================================================================
            ' 1. Definimos la ruta del clon temporal estrictamente en "Mis Documentos" (Donde hay permiso MSIX)
            Dim carpetaDocumentos As String = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)
            Dim carpetaAppOficial As String = IO.Path.Combine(carpetaDocumentos, "ContaHogar3.0")
            Dim RutaClonMigrada As String = IO.Path.Combine(carpetaAppOficial, "CHDB2_MIGRADA.mdb")
            Dim RutaOriginalVieja As String = ""

            ' 2. Configuramos el buscador oficial de archivos de Windows
            Using ofd As New OpenFileDialog()
                ofd.Title = "Selecciona la base de datos antigua (CHDB2.mdb) para importar"
                ofd.Filter = "Base de datos ContaHogar 2.0 (CHDB2.mdb)|CHDB2.mdb|Todos los archivos (*.*)|*.*"
                ' Sugerimos por defecto la ruta típica donde moría el programa viejo para ahorrarle trabajo al usuario
                Dim rutaPorDefectoVieja As String = "C:\Program Files (x86)\ContaHogar"
                If Directory.Exists(rutaPorDefectoVieja) Then
                    ofd.InitialDirectory = rutaPorDefectoVieja
                Else
                    ofd.InitialDirectory = carpetaDocumentos
                End If

                ' 3. 🎯 LA JUGADA MAESTRA: Si el archivo existe en la ruta típica, lo pre-seleccionamos automáticamente
                Dim rutaFisicaTipica As String = IO.Path.Combine(rutaPorDefectoVieja, "CHDB2.mdb")
                If File.Exists(rutaFisicaTipica) Then
                    RutaOriginalVieja = rutaFisicaTipica
                Else
                    ' Si no está en su sitio de nacimiento, le abrimos la ventana dócilmente para que lo busque a mano
                    If ofd.ShowDialog() = DialogResult.OK Then
                        RutaOriginalVieja = ofd.FileName
                    Else
                        ' Si el usuario cancela la búsqueda, apagamos la redonda y abortamos de forma limpia
                        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
                        Me.Cursor = Cursors.Default
                        Exit Sub
                    End If
                End If
            End Using

            ' 4. Duplicamos el archivo seleccionado hacia el clon seguro de laboratório en Mis Documentos
            If File.Exists(RutaClonMigrada) Then File.Delete(RutaClonMigrada)
            File.Copy(RutaOriginalVieja, RutaClonMigrada)

            ' =========================================================================
            ' 🌟 FLECO: ENCENDEMOS LA REDONDITA GIRATORIA (UX Premium)
            ' =========================================================================
            Me.Cursor = Cursors.WaitCursor

            ' =========================================================================
            ' 🌟 FLECO EL CORTAFUEGOS DEL PASO A (Evita dobles migraciones)
            ' =========================================================================
            ' Creamos el clon temporal en el disco duro
            If File.Exists(RutaClonMigrada) Then File.Delete(RutaClonMigrada)
            File.Copy(RutaOriginalVieja, RutaClonMigrada)
            ' Tu Paso 1 biológico interroga si la columna sigue siendo Texto
            Dim necesitaActualizar As Boolean = False
            Dim stringConexionClon As String = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & RutaClonMigrada & ";"
            Using conexionClon As New OleDbConnection(stringConexionClon)
                Using cmdClonVerificar As New OleDbCommand("SELECT TOP 1 ConceptoAPU FROM apuntes", conexionClon)
                    Try
                        conexionClon.Open()
                        Using adapter As New OleDbDataAdapter(cmdClonVerificar)
                            Dim dtPrueba As New DataTable()
                            adapter.Fill(dtPrueba)
                            If dtPrueba.Columns("ConceptoAPU").DataType = GetType(String) Then necesitaActualizar = True
                        End Using
                    Catch
                        necesitaActualizar = False
                    End Try
                End Using
            End Using
            ' Si la base ya tiene IDs numéricos, limpia el clon y frena el Sub en seco
            If Not necesitaActualizar Then
                If File.Exists(RutaClonMigrada) Then File.Delete(RutaClonMigrada)
                MsgBox(rmse.GetString("MsgExisteClonMigracion"), MsgBoxStyle.Information, rmse.GetString("AppDisplayName"))
                Exit Sub
            End If
            ' Lanzamos tu rutina específica de alteración estructural aislada
            MigrarEstructuraBaseDatosExterna(RutaClonMigrada)
            ' =========================================================================
            ' 🚀 FASE B: MOTOR DE VOLCADO INTELIGENTE POR TEXTO (Coherencia Total)
            ' =========================================================================
            Dim connClonString As String = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & RutaClonMigrada & ";"
            Dim connDestinoString As String = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & vRuta & ";"
            ' Abrimos las dos compuertas principales una sola vez para todas las tablas
            Using connClon As New OleDbConnection(connClonString)
                Using connDestino As New OleDbConnection(connDestinoString)
                    Try
                        connClon.Open()
                        connDestino.Open()
                        ' =========================================================================
                        ' 📌 TRAMO B.1: VOLCADO DE APUNTES DIARIOS CON AUTO-CREACIÓN EN CALIENTE
                        ' =========================================================================
                        ' Leemos los campos de texto originales directos de la base vieja
                        Dim sqlSelectClon As String = "SELECT FechaAPU, ConceptoAPU, DescripcionAPU, ImporteAPU, EjercicioAPU, NotasAPU, CuentaAPU FROM APUNTES"
                        Using cmdClon As New OleDbCommand(sqlSelectClon, connClon)
                            Using reader As OleDbDataReader = cmdClon.ExecuteReader()
                                ' Verificación limpia en tu base de datos destino (IDs numéricos nativos)
                                Dim sqlCheck As String = "SELECT COUNT(*) FROM APUNTES WHERE FechaAPU = ? AND ConceptoAPU = ? AND DescripcionAPU = ? AND ImporteAPU = ? AND EjercicioAPU = ? AND NotasAPU = ? AND CuentaAPU = ?"
                                Using cmdCheck As New OleDbCommand(sqlCheck, connDestino)
                                    cmdCheck.Parameters.Clear()
                                    cmdCheck.Parameters.Add("?", OleDbType.Date)
                                    cmdCheck.Parameters.Add("?", OleDbType.Integer)
                                    cmdCheck.Parameters.Add("?", OleDbType.VarChar)
                                    cmdCheck.Parameters.Add("?", OleDbType.Currency)
                                    cmdCheck.Parameters.Add("?", OleDbType.Integer)
                                    cmdCheck.Parameters.Add("?", OleDbType.VarChar)
                                    cmdCheck.Parameters.Add("?", OleDbType.Integer)
                                    ' Inserción relacional pura y directa en la tabla de destino real
                                    Dim sqlInsert As String = "INSERT INTO APUNTES (FechaAPU, ConceptoAPU, DescripcionAPU, ImporteAPU, EjercicioAPU, NotasAPU, CuentaAPU) VALUES (?, ?, ?, ?, ?, ?, ?)"
                                    Using cmdInsert As New OleDbCommand(sqlInsert, connDestino)
                                        cmdInsert.Parameters.Clear()
                                        cmdInsert.Parameters.Add("?", OleDbType.Date)
                                        cmdInsert.Parameters.Add("?", OleDbType.Integer)
                                        cmdInsert.Parameters.Add("?", OleDbType.VarChar)
                                        cmdInsert.Parameters.Add("?", OleDbType.Currency)
                                        cmdInsert.Parameters.Add("?", OleDbType.Integer)
                                        cmdInsert.Parameters.Add("?", OleDbType.VarChar)
                                        cmdInsert.Parameters.Add("?", OleDbType.Integer)
                                        ' TRADUCTORES QUIRÚRGICOS: Buscan el ID real en tu base buena usando la palabra exacta en mayúsculas
                                        Dim cmdIdCON As New OleDbCommand("SELECT IdConceptoCON FROM conceptos WHERE CodigoCON = ? OR DescripcionCON = ?", connDestino)
                                        cmdIdCON.Parameters.Add("?", OleDbType.VarChar)
                                        cmdIdCON.Parameters.Add("?", OleDbType.VarChar)
                                        Dim cmdIdCUE As New OleDbCommand("SELECT IdCuentaCUE FROM cuentas WHERE NombreCUE = ?", connDestino)
                                        cmdIdCUE.Parameters.Add("?", OleDbType.VarChar)
                                        Dim contador As Integer = 0
                                        While reader.Read()
                                            Dim vFecha As Object = If(reader.IsDBNull(0), DBNull.Value, reader.GetValue(0))
                                            Dim txtConceptoViejo As String = If(reader.IsDBNull(1), "VARIOS", reader.GetValue(1).ToString().Trim().ToUpper())
                                            Dim vDescripcion As Object = If(reader.IsDBNull(2), DBNull.Value, reader.GetValue(2))
                                            Dim vImporte As Object = If(reader.IsDBNull(3), DBNull.Value, reader.GetValue(3))
                                            Dim vEjercicio As Object = If(reader.IsDBNull(4), DBNull.Value, Convert.ToInt32(reader.GetValue(4)))
                                            Dim vNotas As Object = If(reader.IsDBNull(5), DBNull.Value, reader.GetValue(5))
                                            Dim txtCuentaVieja As String = If(reader.IsDBNull(6), "VARIOS", reader.GetValue(6).ToString().Trim().ToUpper())
                                            ' --- RESOLUCIÓN INTELIGENTE DE CONCEPTOS ---
                                            Dim idConceptoReal As Integer = 1
                                            cmdIdCON.Parameters(0).Value = txtConceptoViejo
                                            cmdIdCON.Parameters(1).Value = txtConceptoViejo
                                            Dim resC = cmdIdCON.ExecuteScalar()

                                            If resC IsNot Nothing AndAlso Not IsDBNull(resC) Then
                                                idConceptoReal = Convert.ToInt32(resC)
                                            Else
                                                ' Si NO existe, lo creamos en tu base buena al vuelo interrogando al pasado
                                                Try
                                                    Dim cmdMaxCon As New OleDbCommand("SELECT MAX(IdConceptoCON) FROM conceptos", connDestino)
                                                    Dim maxC = cmdMaxCon.ExecuteScalar()
                                                    Dim nuevoIdCON As Integer = If(maxC IsNot Nothing AndAlso Not IsDBNull(maxC), Convert.ToInt32(maxC) + 1, 2)

                                                    ' 🚀 LA JUGADA MAESTRA: Viajamos al clon a buscar el tipo original real de ese concepto
                                                    Dim tipoOriginalViejo As String = "GASTO" ' Salvavidas base
                                                    Dim cmdBuscaTipo As New OleDbCommand("SELECT TipoCON FROM conceptos WHERE CodigoCON = ?", connClon)
                                                    cmdBuscaTipo.Parameters.AddWithValue("?", txtConceptoViejo)
                                                    Dim resTipo = cmdBuscaTipo.ExecuteScalar()

                                                    ' Si lo encuentra en el pasado, capturamos su tipo biológico (GASTO, INGRESO)
                                                    If resTipo IsNot Nothing AndAlso Not IsDBNull(resTipo) Then
                                                        tipoOriginalViejo = resTipo.ToString().Trim().ToUpper()
                                                    End If

                                                    ' Inserción simétrica perfecta en tu base de datos buena
                                                    Dim cmdInsCon As New OleDbCommand("INSERT INTO conceptos (IdConceptoCON, CodigoCON, DescripcionCON, TipoCON) VALUES (?, ?, ?, ?)", connDestino)
                                                    cmdInsCon.Parameters.AddWithValue("?", nuevoIdCON)
                                                    cmdInsCon.Parameters.AddWithValue("?", txtConceptoViejo)
                                                    cmdInsCon.Parameters.AddWithValue("?", txtConceptoViejo)
                                                    cmdInsCon.Parameters.AddWithValue("?", tipoOriginalViejo) ' 🎯 Inyectamos el tipo real rescatado
                                                    cmdInsCon.ExecuteNonQuery()

                                                    idConceptoReal = nuevoIdCON
                                                Catch
                                                    idConceptoReal = 1
                                                End Try
                                            End If

                                            ' --- RESOLUCIÓN INTELIGENTE DE CUENTAS BANCARIAS ---
                                            Dim idCuentaReal As Integer = 1
                                            cmdIdCUE.Parameters(0).Value = txtCuentaVieja
                                            Dim resQ = cmdIdCUE.ExecuteScalar()

                                            If resQ IsNot Nothing AndAlso Not IsDBNull(resQ) Then
                                                idCuentaReal = Convert.ToInt32(resQ)
                                            Else
                                                ' Si el usuario creó una cuenta vieja que no está en la nueva, se da de alta sola (Tipo 1 por defecto)
                                                Try
                                                    Dim cmdMaxCue As New OleDbCommand("SELECT MAX(IdCuentaCUE) FROM cuentas", connDestino)
                                                    Dim maxQ = cmdMaxCue.ExecuteScalar()
                                                    Dim nuevoIdCUE As Integer = If(maxQ IsNot Nothing AndAlso Not IsDBNull(maxQ), Convert.ToInt32(maxQ) + 1, 2)

                                                    Dim cmdInsCue As New OleDbCommand("INSERT INTO cuentas (IdCuentaCUE, NombreCUE, NumeroCUE, TipoCUE, NotasCUE) VALUES (?, ?, 'MIGRADA', 1, 'Cuenta importada automáticamente')", connDestino)
                                                    cmdInsCue.Parameters.AddWithValue("?", nuevoIdCUE)
                                                    cmdInsCue.Parameters.AddWithValue("?", txtCuentaVieja)
                                                    cmdInsCue.ExecuteNonQuery()
                                                    idCuentaReal = nuevoIdCUE
                                                Catch
                                                    idCuentaReal = 1
                                                End Try
                                            End If

                                            ' Sincronizamos los parámetros del verificador en destino
                                            cmdCheck.Parameters(0).Value = vFecha
                                            cmdCheck.Parameters(1).Value = idConceptoReal
                                            cmdCheck.Parameters(2).Value = vDescripcion
                                            cmdCheck.Parameters(3).Value = vImporte
                                            cmdCheck.Parameters(4).Value = vEjercicio
                                            cmdCheck.Parameters(5).Value = vNotas
                                            cmdCheck.Parameters(6).Value = idCuentaReal
                                            If Convert.ToInt32(cmdCheck.ExecuteScalar()) = 0 Then

                                                cmdInsert.Parameters(0).Value = vFecha
                                                cmdInsert.Parameters(1).Value = idConceptoReal
                                                cmdInsert.Parameters(2).Value = vDescripcion
                                                cmdInsert.Parameters(3).Value = If(IsNumeric(vImporte), Math.Round(ConvertirDecimalSeguro(vImporte), 2), vImporte)
                                                cmdInsert.Parameters(4).Value = vEjercicio
                                                cmdInsert.Parameters(5).Value = vNotas
                                                cmdInsert.Parameters(6).Value = idCuentaReal
                                                cmdInsert.ExecuteNonQuery()
                                                contador += 1
                                            End If
                                        End While
                                        MsgBox(rmse.GetString("TransferenciaApuntes") & ". " & contador.ToString() & " " & rmse.GetString("RegistrosCopiados"), MsgBoxStyle.Information, rmse.GetString("$this.Text"))
                                    End Using
                                End Using
                            End Using
                        End Using
                        ' =========================================================================
                        ' 🚀 FASE B.1.5: VOLCADO SIMÉTRICO DE AÑOS (EJERCICIOS)
                        ' =========================================================================
                        Dim sqlSelectEje As String = "SELECT EjercicioEJE FROM ejercicios"
                        Using cmdClonEje As New OleDbCommand(sqlSelectEje, connClon)
                            Using readerEJE As OleDbDataReader = cmdClonEje.ExecuteReader()

                                Dim sqlCheckEje As String = "SELECT COUNT(*) FROM ejercicios WHERE EjercicioEJE = ?"
                                Using cmdCheckEje As New OleDbCommand(sqlCheckEje, connDestino)
                                    cmdCheckEje.Parameters.Clear()
                                    cmdCheckEje.Parameters.Add("?", OleDbType.Integer)

                                    Dim sqlInsertEje As String = "INSERT INTO ejercicios (EjercicioEJE) VALUES (?)"
                                    Using cmdInsertEje As New OleDbCommand(sqlInsertEje, connDestino)
                                        cmdInsertEje.Parameters.Clear()
                                        cmdInsertEje.Parameters.Add("?", OleDbType.Integer)

                                        Dim contEje As Integer = 0

                                        While readerEJE.Read()
                                            Dim vAnio As Object = If(readerEJE.IsDBNull(0), Date.Today.Year, Convert.ToInt32(readerEJE.GetValue(0)))

                                            cmdCheckEje.Parameters(0).Value = vAnio

                                            If Convert.ToInt32(cmdCheckEje.ExecuteScalar()) = 0 Then
                                                cmdInsertEje.Parameters(0).Value = vAnio
                                                cmdInsertEje.ExecuteNonQuery()
                                                contEje += 1
                                            End If
                                        End While
                                    End Using
                                End Using
                            End Using
                        End Using

                        ' 🌟 CERROJO DE ORO: Recogemos errores generales y cerramos las conexiones principales
                    Catch ex As Exception
                        MsgBox(rmse.GetString("ErrorTransferenciaApuntes") & ": " & ex.Message, MsgBoxStyle.Critical, resManager.GetString("Error"))
                    End Try
                End Using ' 🔒 Cierra biológico definitivo de connDestino
            End Using ' 🔒 Cierra biológico definitivo de connClon

            ' =========================================================================
            ' 🚀 FASE C: PURGA DE LIMPIEZA TOTAL Y NUEVO CARTEL ÚNICO
            ' =========================================================================
            Try
                If File.Exists(RutaClonMigrada) Then File.Delete(RutaClonMigrada)
            Catch
            End Try
            ' El gran cartel de la victoria comercial premium final
            MsgBox(rmse.GetString("ImportaciónRelacionalCompletada"), MsgBoxStyle.Information, rmse.GetString("ActualizacionCompletada"))
            ' =========================================================================
            ' 🌟 APAGAMOS LA REDONDA QUE GIRA: Libertad al ratón pase lo que pase
            ' =========================================================================
        End If
        Me.Cursor = Cursors.Default
        TsLabelFormulario.ForeColor = Color.Black
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub BtnCambiarEjercicioActivo_Click(sender As Object, e As EventArgs) Handles BtnCambiarEjercicioActivo.Click
        CambiarEjercicioActivoToolStripMenuItem.PerformClick()
    End Sub

    Private Sub CambiarEjercicioActivoToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles CambiarEjercicioActivoToolStripMenuItem.Click
        TsLabelFormulario.Text = rmse.GetString("CambiarEjercicioActivoToolStripMenuItem.Text")
        ' Comprobamos si existe un identificador asociado.
        If ((frmSeleccionEjercicio Is Nothing) OrElse (Not frmSeleccionEjercicio.IsHandleCreated)) Then
            frmSeleccionEjercicio = New SeleccionEjercicio
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmSeleccionEjercicio)
        ' Llamamos al formulario de manera modal.
        frmSeleccionEjercicio.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmSeleccionEjercicio.Dispose()
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub BtnAcercade_Click(sender As Object, e As EventArgs) Handles BtnAcercade.Click
        AcercaDeToolStripMenuItem.PerformClick()
    End Sub

    Private Sub AcercaDeToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles AcercaDeToolStripMenuItem.Click
        ' 1. Cambiar el texto de la barra de estado
        TsLabelFormulario.Text = rmse.GetString("AcercaDeToolStripMenuItem.Text")
        ' 2. Controlar la instancia física del formulario de forma tradicional
        If ((frmAcercaDe Is Nothing) OrElse (Not frmAcercaDe.IsHandleCreated)) Then
            frmAcercaDe = New AcercaDe
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmAcercaDe)
        ' 4. Configurar el posicionamiento manual obligatorio
        frmAcercaDe.StartPosition = FormStartPosition.Manual
        ' 5. Calcular las coordenadas definitivas con tu ajuste de +10
        Dim posX As Integer = Me.Left + (Me.Width - frmAcercaDe.Width) \ 2
        Dim posY As Integer = Me.Top + 10
        If posX < 0 Then posX = 0
        ' 6. Fijar la ubicación calculada y abrir la ventana
        frmAcercaDe.Location = New System.Drawing.Point(posX, posY)
        frmAcercaDe.ShowDialog()
        ' 7. Destrucción explícita al cerrar
        frmAcercaDe.Dispose()
        ' 8. IMPORTANTE: Limpiar la variable manual para evitar el error de objeto destruido
        frmAcercaDe = Nothing
        ' 9. Restaurar el texto de espera de la barra
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub BtnPreferencias_Click(sender As Object, e As EventArgs) Handles BtnPreferencias.Click
        PreferenciasToolStripMenuItem.PerformClick()
    End Sub

    Private Sub PreferenciasToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles PreferenciasToolStripMenuItem.Click
        TsLabelFormulario.Text = rmse.GetString("PreferenciasToolStripMenuItem.Text")
        ' Comprobamos si existe un identificador asociado.
        If ((frmPreferencias Is Nothing) OrElse (Not frmPreferencias.IsHandleCreated)) Then
            frmPreferencias = New Preferencias
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmPreferencias)
        ' Llamamos al formulario de manera modal.
        frmPreferencias.ShowDialog()
        'MessageBox.Show("Se ha cerrado el formulario.")
        ' Destruimos el formulario.
        frmPreferencias.Dispose()
        Me.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & rmse.GetString("MsgEspera")
    End Sub

    Private Sub BarraDeHerramientasMenu_Click(sender As Object, e As EventArgs) Handles BarraDeHerramientasMenu.Click
        If BarraDeHerramientasMenu.Checked Then
            My.Settings.BarraHerramientas = True
        Else
            My.Settings.BarraHerramientas = False
        End If
        Cambiarbarraherramientas()
        My.Settings.Save()
    End Sub

    Private Sub BarraDeEstadoMenu_Click(sender As Object, e As EventArgs) Handles BarraDeEstadoMenu.Click
        If BarraDeEstadoMenu.Checked Then
            My.Settings.BarraEstado = True
        Else
            My.Settings.BarraEstado = False
        End If
        Cambiarbarraestado()
        My.Settings.Save()
    End Sub

    Private Sub BarraYMenuConColores_Click(sender As Object, e As EventArgs) Handles BarraYMenuConColores.Click
        If BarraYMenuConColores.Checked Then
            My.Settings.MenuColores = True
        Else
            My.Settings.MenuColores = False
        End If
        CambiarColorBarraMenu()
        My.Settings.Save()
    End Sub

    Private Sub LogoBuhoVisibleToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles LogoBuhoVisibleToolStripMenuItem.Click
        If LogoBuhoVisibleToolStripMenuItem.Checked Then
            My.Settings.LogoBuho = True
        Else
            My.Settings.LogoBuho = False
        End If
        My.Settings.Save()
        If My.Settings.LogoBuho = True Then
            PictureBox1.Visible = True
        Else
            PictureBox1.Visible = False
        End If
    End Sub

    Private Sub BtnAyuda_Click(sender As Object, e As EventArgs) Handles BtnAyuda.Click
        ArchivoDeAyudaToolStripMenuItem.PerformClick()
    End Sub

    Private Sub ArchivoDeAyudaToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ArchivoDeAyudaToolStripMenuItem.Click
        ' 🚀 INVOCACIÓN MAESTRA: Todo el peso lo maneja el módulo Funciones
        AbrirSelectorAyudaInternacional()
    End Sub

    Private Sub BtnIniciarBaseDatos_Click(sender As Object, e As EventArgs) Handles BtnIniciarBaseDatos.Click
        ReiniciarBaseDeDatosToolStripMenuItem.PerformClick()
    End Sub

    Private Sub ReiniciarBaseDeDatosToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ReiniciarBaseDeDatosToolStripMenuItem.Click
        ' 1. SANEAMIENTO PREVENTIVO: Limpiamos la memoria de consultas previas
        cmdMdb1cr.Parameters.Clear()

        ' 2. PRIMERA ALERTA TRADUCIDA (Con tu confirmador inmune al idioma de Windows)
        Dim msgPregunta1 As String = rmse.GetString("MsgVaciarBD") & ": " & vAñoEjercicio.ToString & "?." & vbCrLf & rmse.GetString("MsgVaciarBD2") & NL & rmse.GetString("MsgNoVaciarBD")
        Dim titPregunta1 As String = rmse.GetString("MsgVaciarBD3") & ": " & vAñoEjercicio.ToString

        If ConfirmarAccionTraducida(msgPregunta1, titPregunta1) = MsgBoxResult.No Then
            Exit Sub
        End If

        ' 3. SEGUNDA ALERTA DE SEGURIDAD (Confirmación doble antibloqueos)
        Dim msgPregunta2 As String = rmse.GetString("MsgVaciarBD4") & ": " & vAñoEjercicio.ToString & " ¿Ok?."

        If ConfirmarAccionTraducida(msgPregunta2, titPregunta1) = MsgBoxResult.Yes Then

            ' =========================================================================
            ' 🌟 FASE 1: VACIADO PARAMETRIZADO POR EJERCICIO ANUAL
            ' =========================================================================

            ' A. Eliminar Registro Apuntes Contables (¡Adiós concatenaciones de texto!)
            cmdMdb1cr.CommandText = "DELETE FROM apuntes WHERE EjercicioAPU = ?"
            cmdMdb1cr.Parameters.Clear()
            cmdMdb1cr.Parameters.Add("@eje", OleDbType.Integer).Value = Convert.ToInt32(vAñoEjercicio)
            Try
                cmdMdb1cr.ExecuteNonQuery()
                MsgBox(rmse.GetString("ApuntesContablesVaciado"), MsgBoxStyle.Information)
            Catch ex As Exception
                MsgBox(resManager.GetString("ErrorVaciarApuntes") & ": " & ex.Message, MsgBoxStyle.Critical)
            End Try

            ' B. Eliminar Registros Apuntes Periódicos
            cmdMdb1cr.CommandText = "DELETE FROM apuper WHERE EjercicioAPP = ?"
            cmdMdb1cr.Parameters.Clear()
            cmdMdb1cr.Parameters.Add("@eje", OleDbType.Integer).Value = Convert.ToInt32(vAñoEjercicio)
            Try
                cmdMdb1cr.ExecuteNonQuery()
                MsgBox(rmse.GetString("ApuntesPeriodicosVaciado"), MsgBoxStyle.Information)
            Catch ex As Exception
                MsgBox(resManager.GetString("ErrorVaciarPeriodicos") & ": " & ex.Message, MsgBoxStyle.Critical)
            End Try

            ' C. Eliminar Registros Presupuestos
            cmdMdb1cr.CommandText = "DELETE FROM presupuesto WHERE EjercicioPRE = ?"
            cmdMdb1cr.Parameters.Clear()
            cmdMdb1cr.Parameters.Add("@eje", OleDbType.Integer).Value = Convert.ToInt32(vAñoEjercicio)
            Try
                cmdMdb1cr.ExecuteNonQuery()
                MsgBox(rmse.GetString("PresupuestosVaciado"), MsgBoxStyle.Information)
            Catch ex As Exception
                MsgBox(resManager.GetString("ErrorVaciarPresupuesto") & ": " & ex.Message, MsgBoxStyle.Critical)
            End Try

            '            ' CONCEPTOS Y CUENTAS NO SE ELIMINAN
            '            '***********************************

            ' =========================================================================
            ' FASE 2: TRUNCADO LIMPIO DE TABLAS TEMPORALES DE OPERACIÓN
            ' =========================================================================
            cmdMdb1cr.Parameters.Clear()

            ' Eliminar Registros Tempapu
            Try
                cmdMdb1cr.CommandText = "DELETE FROM tempapu"
                cmdMdb1cr.ExecuteNonQuery()
            Catch ex As Exception
                MsgBox(ex.Message, MsgBoxStyle.Critical)
            End Try

            ' Eliminar Registros Temppre
            Try
                cmdMdb1cr.CommandText = "DELETE FROM temppre"
                cmdMdb1cr.ExecuteNonQuery()
            Catch ex As Exception
                MsgBox(ex.Message, MsgBoxStyle.Critical)
            End Try

            ' Eliminar Registros Tmpprint
            Try
                cmdMdb1cr.CommandText = "DELETE FROM tmpprint"
                cmdMdb1cr.ExecuteNonQuery()
            Catch ex As Exception
                MsgBox(ex.Message, MsgBoxStyle.Critical)
            End Try

            ' 1. Avisamos al usuario con un MsgBox elegante en su idioma
            Dim tituloReinicio As String = resManager.GetString("ReinicioAppVaciar")
            MsgBox(resManager.GetString("MensajeReinicio"), MsgBoxStyle.Information, tituloReinicio)

            ' 2. 🚀 EL TRUCO MAESTRO: Lanzamos una nueva instancia limpia del programa 
            ' y cerramos la actual inmediatamente. Evita corrupciones visuales al 100%.
            Application.Restart()
        End If
    End Sub

    Private Sub BtnCalculadora_Click(sender As Object, e As EventArgs) Handles BtnCalculadora.Click
        CalculadoraToolStripMenuItem.PerformClick()
    End Sub

    Private Sub CalculadoraToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles CalculadoraToolStripMenuItem.Click
        Dim Proceso As New Process()
        Proceso.StartInfo.FileName = "calc.exe"
        Proceso.StartInfo.Arguments = ""
        Proceso.Start()
    End Sub

    Private Sub BtnCopiaSeguridad_Click(sender As Object, e As EventArgs) Handles BtnCopiaSeguridad.Click
        HacerCopiaDeSeguridadToolStripMenuItem.PerformClick()
    End Sub

    Private Sub HacerCopiaDeSeguridadToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles HacerCopiaDeSeguridadToolStripMenuItem.Click
        ' =========================================================================
        ' 🚀 CONFIGURACIÓN DE RUTA SEGURA COMPATIBLE CON MICROSOFT STORE (MSIX)
        ' =========================================================================
        ' Creamos una carpeta de Backups dócil dentro de "Mis Documentos"
        Dim carpetaBackupSegura As String = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "ContaHogar_Backups")

        Try
            If Not Directory.Exists(carpetaBackupSegura) Then
                Directory.CreateDirectory(carpetaBackupSegura)
            End If
        Catch ex As Exception
            carpetaBackupSegura = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)
        End Try

        ' =========================================================================
        ' 🎯 REPARADO MULTIEMPRESA: DINAMIZAMOS EL NOMBRE DEL ARCHIVO DE BACKUP
        ' =========================================================================
        ' Pescamos el nombre del usuario o empresa activa de la sesión (ej: "MARIA")
        Dim perfilActivo As String = txtAvisoBdActiva.Trim().Replace(" ", "_")
        If String.IsNullOrEmpty(perfilActivo) Then perfilActivo = "ContaHogar3.0"

        ' Construimos el nombre cronológico inyectando el perfil al principio (ej: "MARIA_[16102026]_[131500].mdb")
        Dim NombreBaseDatos As String = perfilActivo & "_" & "[" & Now.ToString("ddMMyyyy") & "]" & "[" & Now.ToString("HHmmss") & "]" & ".mdb"
        Dim DataBaseFile As String = vRuta ' Bebe de la variable elástica que tiene el archivo del usuario actual

        ' Configuramos el objeto de diálogo oficial de Windows de forma elástica
        backup.InitialDirectory = carpetaBackupSegura
        backup.Title = "Backup BD Access - " & perfilActivo
        backup.CheckFileExists = False
        backup.CheckPathExists = True
        backup.DefaultExt = "mdb"
        backup.FileName = NombreBaseDatos

        ' REPARADO FILTRO: Abrimos el filtro para que admita cualquier nombre de archivo .mdb de usuario
        backup.Filter = "Access (*.mdb)|*.mdb|All files (*.*)|*.*"
        backup.RestoreDirectory = True

        If backup.ShowDialog = Windows.Forms.DialogResult.OK Then
            Try
                ' 🚀 LA JUGADA MAESTRA: Copiamos la base de datos a la ruta EXACTA elegida por el usuario
                Dim FileDestinoReal As String = backup.FileName

                FileCopy(DataBaseFile, FileDestinoReal)
                MessageBox.Show(rmse.GetString("BackupOk"), "BACKUP", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Catch ex As Exception
                MsgBox(resManager.GetString("ErrorCrearCopiaSeguridad") & ": " & ex.Message, MsgBoxStyle.Critical)
            End Try
        End If
    End Sub

    Private Sub BtnRestaurarCopia_Click(sender As Object, e As EventArgs) Handles BtnRestaurarCopia.Click
        RestaurarCopiaDeSeguridadToolStripMenuItem.PerformClick()
    End Sub

    Private Sub RestaurarCopiaDeSeguridadToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles RestaurarCopiaDeSeguridadToolStripMenuItem.Click
        Dim respuesta As MsgBoxResult = ConfirmarAccionTraducida(rmse.GetString("PreguntaBackup"), rmse.GetString("RestaurarBD"))
        If respuesta = vbYes Then

            ' =========================================================================
            ' 🚀 CONFIGURACIÓN DE RUTA SEGURA COMPATIBLE CON MICROSOFT STORE (MSIX)
            ' =========================================================================
            Dim carpetaBackupSegura As String = IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "ContaHogar_Backups")

            If Not Directory.Exists(carpetaBackupSegura) Then
                carpetaBackupSegura = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)
            End If

            Dim RestoreFile As String = vRuta ' Bebe de la variable elástica que tiene la empresa activa

            ' Configuramos el objeto de diálogo de forma elástica
            restore.InitialDirectory = carpetaBackupSegura
            restore.Title = rmse.GetString("RestaurarBD")
            restore.CheckFileExists = True
            restore.CheckPathExists = True
            restore.DefaultExt = "mdb"

            ' REPARADO FILTRO: Abrimos el filtro para que el usuario pueda ver cualquier backup .mdb de sus perfiles
            restore.Filter = "Access (*.mdb)|*.mdb|All files (*.*)|*.*"
            restore.RestoreDirectory = True

            If restore.ShowDialog = Windows.Forms.DialogResult.OK Then
                Try
                    ' =========================================================================
                    ' 🛡️ ESCUDO DE PROTECCIÓN CRUZADA DE EMPRESAS (Seguridad Comercial)
                    ' =========================================================================
                    Dim nombreArchivoSeleccionado As String = IO.Path.GetFileName(restore.FileName).ToUpper()
                    Dim perfilActivo As String = txtAvisoBdActiva.Trim().ToUpper().Replace(" ", "_")

                    ' Si el archivo que va a restaurar no empieza por el nombre de su usuario activo, alertamos
                    If Not nombreArchivoSeleccionado.StartsWith(perfilActivo) Then
                        Dim msgAdvertencia As String = "¡ALERTA DE SEGURIDAD!" & vbCrLf & vbCrLf &
                                                       $"Estás logueado en la empresa '{txtAvisoBdActiva.Trim()}', pero el archivo que has seleccionado parece pertenecer a otra copia ({IO.Path.GetFileName(restore.FileName)})." & vbCrLf & vbCrLf &
                                                       "¿Estás COMPLETAMENTE SEGURO de que quieres machacar los datos actuales con esta copia de seguridad?"

                        If MsgBox(msgAdvertencia, MsgBoxStyle.YesNo + MsgBoxStyle.Critical, "Aviso de Sobreescritura Cruzada") = MsgBoxResult.No Then
                            Exit Sub ' Cancelamos el proceso de forma dócil sin romper nada
                        End If
                    End If

                    ' =========================================================================
                    ' 🚀 LA JUGADA MAESTRA: Cerramos grifos y machacamos de forma segura
                    ' =========================================================================
                    ' Forzamos el cierre de la conexión en la RAM antes de machacar el archivo físico para evitar bloqueos
                    If conexion1 IsNot Nothing AndAlso conexion1.State = ConnectionState.Open Then
                        conexion1.Close()
                    End If

                    ' Copiamos y machacamos el .mdb correspondiente de Mis Documentos
                    FileCopy(restore.FileName, RestoreFile)
                    MessageBox.Show(rmse.GetString("RestaurarOk"), rmse.GetString("Restaurar"), MessageBoxButtons.OK, MessageBoxIcon.Information)

                    ' 1. Avisamos al usuario con un MsgBox en su idioma
                    Dim tituloReinicio As String = resManager.GetString("ReinicioAppRestore")
                    MsgBox(resManager.GetString("MensajeReinicio"), MsgBoxStyle.Information, tituloReinicio)

                    ' 2. ¡REINICIO LIMPIO! Lanzamos una nueva instancia y cerramos la actual
                    Application.Restart()
                    End

                Catch ex As Exception
                    MsgBox(rmse.GetString("ErrorCriticoRestauracion") & ": " & ex.Message, MsgBoxStyle.Critical)
                End Try
            End If
        End If
    End Sub

    Private Sub BtnSalir_Click(sender As Object, e As EventArgs) Handles BtnSalir.Click
        SalirMenu.PerformClick()
    End Sub

    Private Sub SalirMenu_Click(sender As Object, e As EventArgs) Handles SalirMenu.Click
        Me.Close()
        End
    End Sub

    Private Sub Main_FormClosing(sender As Object, e As FormClosingEventArgs) Handles MyBase.FormClosing

        Try
            Dim key As Microsoft.Win32.RegistryKey = Microsoft.Win32.Registry.CurrentUser.CreateSubKey("Software\ContaHogar")

            ' 1. POSICIÓN Y MEDIDAS (Solo si la ventana se cierra en estado normal)
            If Me.WindowState = FormWindowState.Normal Then
                key.SetValue("Ventana_Left", Me.Left.ToString())
                key.SetValue("Ventana_Top", Me.Top.ToString())
                key.SetValue("Ventana_Width", Me.Width.ToString())
                key.SetValue("Ventana_Height", Me.Height.ToString())

                ' 🌟 NUEVO: Guardamos también en tus Settings locales SOLO si está en modo normal
                My.Settings.PantallaAncho = Me.Width
                My.Settings.PantallaAlto = Me.Height
                My.Settings.Posicion = Me.Location.ToString()
            End If

            ' 2. IDIOMA ACTUAL
            key.SetValue("IdiomaGuardado", My.Settings.CulturaUsuario)

            ' 3. 🎨 PREFERENCIA DEL MENÚ CON COLORES (Centralizado aquí)
            ' Miramos cómo terminó el Check del menú y guardamos el "SI" o el "NO"
            If BarraYMenuConColores.Checked Then
                key.SetValue("MenuSinColores", "NO")
            Else
                key.SetValue("MenuSinColores", "SI")
            End If

            ' Ruta de la exportación a Excel (si el usuario la ha cambiado en Preferencias)
            key.SetValue("RutaExportacionExcel", My.Settings.PathExportar)


            ' 4. [AQUÍ PUEDES AÑADIR MÁS COMPROBACIONES EN EL FUTURO]
            ' Ejemplo: key.SetValue("UltimoUsuario", My.Settings.Usuario)

            key.Close()
        Catch
            ' Cortafuegos para asegurar que el programa se cierre pase lo que pase
        End Try

        Try
            ' Contamos las pantallas activas de forma directa y limpia sin bucles
            My.Settings.Pantallas = Screen.AllScreens.Length

            ' Consolidamos los datos en el disco duro del usuario
            My.Settings.Save()
        Catch ex As Exception
            ' Evitamos que un fallo al guardar las coordenadas congele el cierre de la app
        End Try

        ' Garantizamos que el formulario se cierre en paz bajo cualquier circunstancia
        e.Cancel = False
    End Sub

    Private Sub BtnHistorialVersiones_Click(sender As Object, e As EventArgs) Handles BtnHistorialVersiones.Click
        HistorialDeVersionesToolStripMenuItem.PerformClick()
    End Sub

    Private Sub HistorialDeVersionesToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles HistorialDeVersionesToolStripMenuItem.Click
        AbrirHistorialVersionesInternacional()
    End Sub

    Private Sub BtnStore_Click(sender As Object, e As EventArgs) Handles BtnStore.Click
        Dim vinculoProfundo As String = "ms-windows-store://pdp/?ProductId=9mwdq6fk2p72"
        Try
            System.Diagnostics.Process.Start(New System.Diagnostics.ProcessStartInfo(vinculoProfundo) With {.UseShellExecute = True})
        Catch ex As Exception
            System.Diagnostics.Process.Start(New System.Diagnostics.ProcessStartInfo("https://microsoft.com") With {.UseShellExecute = True})
        End Try
        Application.Exit()
        Return
    End Sub

    Private Sub BtnEstrella_Click(sender As Object, e As EventArgs) Handles ValorarToolStripMenuItem.Click, BtnEstrella.Click
        Try
            ' Lanzamos el protocolo URI directo a la sección de reseñas en minúsculas
            Dim urlReview As String = "ms-windows-store://review/?ProductId=9mwdq6fk2p72"

            ' Despierta el proceso nativo del sistema operativo para abrir la Tienda de Windows
            System.Diagnostics.Process.Start(New System.Diagnostics.ProcessStartInfo(urlReview) With {.UseShellExecute = True})

        Catch ex As Exception
            ' Salvavidas por si el PC tuviera la tienda deshabilitada
            MsgBox("No se pudo abrir la Microsoft Store: " & ex.Message, MsgBoxStyle.Exclamation)
        End Try
    End Sub

    Private Sub AnálisisGastosToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles AnálisisGastosToolStripMenuItem.Click
        TsLabelFormulario.Text = If(resManager.GetString("AnalisisGastos"), "Analisis Gastos")

        ' Comprobamos si ya está abierto; si no lo está, lo creamos
        If ((frmAnalisisGastos Is Nothing) OrElse (Not frmAnalisisGastos.IsHandleCreated)) Then
            frmAnalisisGastos = New AnalisisGastos
            ActualizarTextosFormulario(frmAnalisisGastos)
            frmAnalisisGastos.Show(Me) ' Pasar 'Me' lo mantiene siempre por delante de la ventana principal sin bloquearla
        Else
            ' Si ya estaba abierto en segundo plano, lo traemos al frente y lo refrescamos
            If frmAnalisisGastos.WindowState = FormWindowState.Minimized Then
                frmAnalisisGastos.WindowState = FormWindowState.Normal
            End If
            frmAnalisisGastos.BringToFront()
            frmAnalisisGastos.ActualizarAnalisisCompleto()
        End If
    End Sub

    Private Sub CambiarColorBarraMenu()
        If My.Settings.MenuColores = True Then
            ArchivoToolStripMenuItem.ForeColor = Color.Green
            VerToolStripMenuItem.ForeColor = Color.Black
            MantenimientosToolStripMenuItem.ForeColor = Color.Magenta
            ApuntesToolStripMenuItem.ForeColor = Color.Blue
            PresupuestosToolStripMenuItem.ForeColor = Color.Red
            InformesToolStripMenuItem.ForeColor = Color.Black
            HerramientasToolStripMenuItem.ForeColor = Color.Brown
            AyudaToolStripMenuItem.ForeColor = Color.Orange
            ToolStripLabel12.BackColor = Color.Green
            ToolStripLabel16.BackColor = Color.Magenta
            ToolStripLabel2.BackColor = Color.Blue
            ToolStripLabel6.BackColor = Color.Red
            ToolStripLabel8.BackColor = Color.Brown
            ToolStripLabel10.BackColor = Color.Orange
            ToolStripLabel4.BackColor = Color.Green
            ToolStripLabel1.BackColor = Color.Magenta
            ToolStripLabel3.BackColor = Color.Blue
            ToolStripLabel7.BackColor = Color.Red
            ToolStripLabel13.BackColor = Color.Brown
            ToolStripLabel5.BackColor = Color.Orange
        Else
            ArchivoToolStripMenuItem.ForeColor = Color.Black
            VerToolStripMenuItem.ForeColor = Color.Black
            MantenimientosToolStripMenuItem.ForeColor = Color.Black
            ApuntesToolStripMenuItem.ForeColor = Color.Black
            PresupuestosToolStripMenuItem.ForeColor = Color.Black
            InformesToolStripMenuItem.ForeColor = Color.Black
            HerramientasToolStripMenuItem.ForeColor = Color.Black
            AyudaToolStripMenuItem.ForeColor = Color.Black
            ToolStripLabel12.BackColor = Color.Transparent
            ToolStripLabel16.BackColor = Color.Transparent
            ToolStripLabel2.BackColor = Color.Transparent
            ToolStripLabel6.BackColor = Color.Transparent
            ToolStripLabel8.BackColor = Color.Transparent
            ToolStripLabel10.BackColor = Color.Transparent
            ToolStripLabel4.BackColor = Color.Transparent
            ToolStripLabel1.BackColor = Color.Transparent
            ToolStripLabel3.BackColor = Color.Transparent
            ToolStripLabel7.BackColor = Color.Transparent
            ToolStripLabel13.BackColor = Color.Transparent
            ToolStripLabel5.BackColor = Color.Transparent
        End If
    End Sub

    Private Sub Cambiarbarraherramientas()
        If My.Settings.BarraHerramientas = True Then
            BarraDeHerramientas.Visible = True
        Else
            BarraDeHerramientas.Visible = False
        End If
    End Sub

    Private Sub Cambiarbarraestado()
        If My.Settings.BarraEstado = True Then
            BarraDeEstado.Visible = True
        Else
            BarraDeEstado.Visible = False
        End If
    End Sub

    Private Sub FrmPrincipal_Move(sender As Object, e As EventArgs) Handles MyBase.Move
        ' Me.Left es la posición X actual en la pantalla
        ' Me.Top es la posición Y actual en la pantalla
        posX = Me.Left
        posY = Me.Top

        ' Ejemplo: Mostrar la posición en la barra de título en tiempo real
        'Me.Text = $"Posición X: {posX} | Y: {posY}"
    End Sub

    'Boton para actualizar resx Manager con los excel

    'Cómo adaptarlo para otros idiomas en el futuroEn el código que tienes en tu botón,
    'solo debes localizar las líneas donde pone "G" y cambiarlas por la letra de la columna
    'del idioma que quieras actualizar.Por ejemplo, si el Inglés está en la columna H de tus archivos de Excel,
    'modificarías estas 3 líneas estratégicas en tu código:En la lectura de 'Casi' (Fila 27 aprox.):vb'
    'Cambias "G" por "H" (o la letra del inglés)
    'Dim valorG As String = wsCasi.Cell(fila, "H").GetString() 
    'En la comparación de 'Todo' (Fila 49 aprox.):vb' Cambias "G" por "H"
    'Dim celdaGTodo As IXLCell = wsTodo.Cell(fila, "H") 
    'En el mensaje de éxito (Fila 62 aprox.):vbMessageBox.Show($"... en la columna H.", ...)
    'De esta manera, el programa hará exactamente el mismo trabajo quirúrgico con el resto de idiomas,
    'fila a fila, protegiendo las Keys duplicadas de los diferentes formularios y ahorrándote volver a
    'pasar por todo este proceso manual.

    Private Sub ButtonActualizar_Click(sender As Object, e As EventArgs) Handles ButtonActualizar.Click
        ' 1. Configura tus rutas reales
        Dim rutaTodo As String = "C:\Dell\Todo.xlsx"
        Dim rutaCasi As String = "C:\Dell\Casi.xlsx"

        Me.Cursor = Cursors.WaitCursor

        Try
            ' 2. Abrir archivos en memoria
            Using wbTodo As New XLWorkbook(rutaTodo)
                Using wbCasi As New XLWorkbook(rutaCasi)

                    Dim wsTodo As IXLWorksheet = wbTodo.Worksheet(1)
                    Dim wsCasi As IXLWorksheet = wbCasi.Worksheet(1)

                    ' 3. Cargamos el archivo 'Casi' en el diccionario usando Clave Compuesta (B + C)
                    ' Clave: "File|Key" (Ej: "\ActivarSoftware|MyKey"), Valor: Columna G (Catalán)
                    Dim diccionarioCasi As New Dictionary(Of String, String)()
                    Dim ultimaFilaCasi As Integer = wsCasi.LastRowUsed().RowNumber()

                    For fila As Integer = 2 To ultimaFilaCasi
                        Dim fileB As String = wsCasi.Cell(fila, "B").GetString().Trim().ToLower()
                        Dim keyC As String = wsCasi.Cell(fila, "C").GetString().Trim().ToLower()
                        Dim valorG As String = wsCasi.Cell(fila, "G").GetString()

                        ' Creamos el identificador único compuesto
                        Dim claveCompuesta As String = $"{fileB}|{keyC}"

                        If Not String.IsNullOrEmpty(fileB) AndAlso Not String.IsNullOrEmpty(keyC) Then
                            ' Al usar la combinación B+C no habrá duplicados, lo guardamos/actualizamos
                            diccionarioCasi(claveCompuesta) = valorG
                        End If
                    Next

                    ' 4. Recorrer 'Todo' y machacar diferencias comparando la Clave Compuesta
                    Dim ultimaFilaTodo As Integer = wsTodo.LastRowUsed().RowNumber()
                    Dim filasModificadas As Integer = 0

                    For fila As Integer = 2 To ultimaFilaTodo
                        Dim fileBTodo As String = wsTodo.Cell(fila, "B").GetString().Trim().ToLower()
                        Dim keyCTodo As String = wsTodo.Cell(fila, "C").GetString().Trim().ToLower()

                        ' Generamos la misma clave compuesta para buscar
                        Dim claveCompuestaTodo As String = $"{fileBTodo}|{keyCTodo}"

                        ' Si la combinación exacta de Formulario + Key existe en 'Casi'
                        If diccionarioCasi.ContainsKey(claveCompuestaTodo) Then
                            Dim valorG_Casi As String = diccionarioCasi(claveCompuestaTodo)
                            Dim celdaGTodo As IXLCell = wsTodo.Cell(fila, "G")

                            ' Si el catalán actual no coincide con el de 'Casi', se machaca
                            If celdaGTodo.GetString() <> valorG_Casi Then
                                celdaGTodo.SetValue(valorG_Casi)
                                filasModificadas += 1
                            End If
                        End If
                    Next

                    ' 5. Guardar los cambios directamente
                    If filasModificadas > 0 Then
                        wbTodo.Save()
                        MessageBox.Show($"¡Proceso completado con éxito!{Environment.NewLine}Se han machacado {filasModificadas} líneas correctamente usando la combinación de Formulario y Key.",
                                    "Éxito", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    Else
                        MessageBox.Show("El proceso terminó, pero no se encontraron diferencias para modificar en la columna G.",
                                    "Sin cambios", MessageBoxButtons.OK, MessageBoxIcon.Exclamation)
                    End If

                End Using
            End Using

        Catch ex As System.IO.IOException
            MessageBox.Show($"Error de acceso: Asegúrate de cerrar los archivos de Excel.{Environment.NewLine}{Environment.NewLine}Detalle: {ex.Message}",
                        "Archivo Bloqueado", MessageBoxButtons.OK, MessageBoxIcon.Error)
        Catch ex As Exception
            MessageBox.Show($"Ocurrió un error inesperado: {ex.Message}",
                        "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        Finally
            Me.Cursor = Cursors.Default
        End Try
    End Sub

    Public Sub VerificarPruebaInterna()
        Dim diasRestantes As Integer = -1

        Try
            ' Ejecutamos un comando rápido de PowerShell que consulta la API de la Store directamente al OS
            Dim psCommand As String = "$ctx = [Windows.Services.Store.StoreContext]::GetDefault(); " &
                              "$lic = $ctx.GetAppLicenseAsync().GetResults(); " &
                              "if($lic.IsTrial){ " &
                              "  $days = ($lic.ExpirationDate - [DateTimeOffset]::UtcNow).TotalDays; " &
                              "  [Math]::Ceiling($days) " &
                              "}else{ 999 }"

            Dim startInfo As New ProcessStartInfo() With {
            .FileName = "powershell.exe",
            .Arguments = $"-NoProfile -Command ""[void][Window.Services.Store.StoreContext, Windows, ContentType=WindowsRuntime]; {psCommand}""",
            .UseShellExecute = False,
            .RedirectStandardOutput = True,
            .CreateNoWindow = True
        }

            Using process As Process = Process.Start(startInfo)
                ' Espera como máximo 1 segundo (1000 ms) para no congelar la app si no hay Store
                If process.WaitForExit(1000) Then
                    Dim output As String = process.StandardOutput.ReadToEnd().Trim()
                    If Not Integer.TryParse(output, diasRestantes) Then
                        diasRestantes = -1
                    End If
                Else
                    ' Si tarda más de un segundo, cancelamos y forzamos Plan B
                    process.Kill()
                    diasRestantes = -1
                End If
            End Using

        Catch ex As Exception
            diasRestantes = -1 ' Si falla el script, activa el plan B local
        End Try

        ' =========================================================================
        ' 💎 LICENCIA COMPLETA DETECTADA (999) -> EL ESCUDO DEL REGISTRO
        ' =========================================================================
        If diasRestantes = 999 Then
            Try
                ' Guardamos el candado en el Registro de Windows para blindar futuras actualizaciones
                Dim key As Microsoft.Win32.RegistryKey = Microsoft.Win32.Registry.CurrentUser.CreateSubKey("Software\ContaHogar")
                key.SetValue("LicenciaPremium", "SI")
                key.Close()

                ' Seteamos tus variables locales de éxito
                My.Settings.LicenciaActivada = True
                My.Settings.Save()
            Catch
                ' Cortafuegos por si acaso
            End Try

            vAviso2 = False ' Apagamos el aviso de prueba de inmediato
            Exit Sub        ' Salimos airosos, el usuario ya ha comprado la app
        End If

        ' LÍNEA TEMPORAL PARA PRUEBAS: Simulamos que a un usuario real le quedan 5 días
        'diasRestantes = 5


        ' Lógica de control (Plan B local si da -1 o si es trial real)
        If diasRestantes = -1 Then
            If My.Settings.vPantalla = Date.MinValue Then
                My.Settings.vPantalla = Date.Today
                My.Settings.Save()
            End If
            Dim diasPasados As Integer = (Date.Today - My.Settings.vPantalla).Days
            diasRestantes = 30 - diasPasados
        End If
        ' Verificación de expiración
        If diasRestantes <= 0 Then
            MsgBox(resManager.GetString("MsgPeriodoPruebaExpirado"), MsgBoxStyle.Critical, resManager.GetString("PeriodoPrueba"))

            Dim vinculoProfundo As String = "ms-windows-store://pdp/?ProductId=9mwdq6fk2p72"
            Try
                System.Diagnostics.Process.Start(New System.Diagnostics.ProcessStartInfo(vinculoProfundo) With {.UseShellExecute = True})
            Catch ex As Exception
                System.Diagnostics.Process.Start(New System.Diagnostics.ProcessStartInfo("https://microsoft.com") With {.UseShellExecute = True})
            End Try
            End
        ElseIf diasRestantes >= 1 And diasRestantes <= 30 Then
            vAviso2 = True
            vAvisoDiasRestantes = diasRestantes
        End If
    End Sub

    Private Sub VerificarDuplicadosEnCuentas()
        Try
            ' 🔌 Buscamos si algún IdCuentaCUE está repetido en la base de datos
            cmdMdb1cr.CommandText =
            "SELECT COUNT(*) FROM (" &
            "  SELECT IdCuentaCUE FROM cuentas " &
            "  GROUP BY IdCuentaCUE " &
            "  HAVING COUNT(*) > 1" &
            ")"

            idsDuplicadosEncontrados = Convert.ToInt32(cmdMdb1cr.ExecuteScalar())

        Catch ex As Exception
            ' Cortafuegos silencioso para garantizar que la app siempre arranque
        End Try
    End Sub

    Private Sub Principal_Shown(sender As Object, e As EventArgs) Handles MyBase.Shown

        ' Si la consulta devuelve más de 0, es que hay registros corruptos por la actualización vieja
        If idsDuplicadosEncontrados > 0 Then
            ' Avisamos del desajuste inicial de la estructura
            MessageBox.Show(resManager.GetString("AvisoEstructuraCuentas"),
                            resManager.GetString("Mantenimiento"),
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)

            vModoRepararDuplicados = "SI"

            ' Abrimos de forma Modal
            CuentasToolStripMenuItem.PerformClick()
        End If

        ' El mensaje interactivo solo salta cuando frmPrincipal ya está totalmente abierto y listo
        If seHaActualizadoLaApp Then
            If esVersionDeLaStore Then
                ' Formateamos el texto de tu ResX Manager pasando el número de versión a {0}
                textoMensaje = String.Format(resManager.GetString("MsgActualizacionVersionStore"), My.Settings.Version)
            Else

                ' Formateamos el texto de tu ResX Manager pasando el número de versión a {0}
                textoMensaje = String.Format(resManager.GetString("MsgActualizacionVersion"), My.Settings.Version)

            End If
            ' Mostramos el cuadro de diálogo flotando sobre frmPrincipal ya cargado
            Dim respuesta As MsgBoxResult = ConfirmarAccionTraducida(textoMensaje, resManager.GetString("ActualizacionCompletada"))

            ' Si el usuario pulsa "Sí", el menú ya existe y responderá perfectamente al clic simulado
            If respuesta = MsgBoxResult.Yes Then
                HistorialDeVersionesToolStripMenuItem.PerformClick()
            End If
        End If
    End Sub

End Class