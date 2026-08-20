#Requires AutoHotkey v2.0
#SingleInstance Force
#Warn All, Off ; Silencia por completo los avisos estrictos del compilador

; --- CONFIGURACIÓN DE RUTAS ---
rutaExcel := A_MyDocuments "\logate.xlsx" 
rutaAntiguaEscritorio := A_Desktop "\logate.xlsx"

; --- VARIABLES GLOBALES DEL CLIMA ---
Global colorClima := "FFFFCC" 
Global textoClimaBoton := "Cargando..." ; Mensaje inicial rápido


; --- DEFINICIÓN DE FUNCIONES ---

ObtenerColorYClima() {
    Global colorClima, textoClimaBoton
    Local estadoIcono := "☀️"
    
    try {
        whr := ComObject("WinHttp.WinHttpRequest.5.1")
        ; Consultamos a Open-Meteo con las coordenadas exactas de Logroño
        whr.Open("GET", "https://api.open-meteo.com/v1/forecast?latitude=42.4667&longitude=-2.45&current=temperature_2m,weather_code", true)
        whr.Send()
        whr.WaitForResponse(3) 
        
        if (whr.Status == 200) {
            ; Interpretamos la respuesta JSON de forma limpia
            html := ComObject("HTMLFile")
            html.write("<script>var data = " whr.ResponseText ";</script>")
            
            ; Extraemos la temperatura redondeada y el código del tiempo (WMO Code)
            grados := Round(Number(html.parentWindow.data.current.temperature_2m))
            codigoClima := Number(html.parentWindow.data.current.weather_code)
            
            ; Determinar el Icono y Color según el código estándar internacional de la OMM (WMO)
            if (codigoClima >= 51 && codigoClima <= 67) || (codigoClima >= 80 && codigoClima <= 82) {
                estadoIcono := "🌧️" ; Lluvia / Llovizna
                colorClima := "E6E6E6" 
            } else if (codigoClima >= 1 && codigoClima <= 3) {
                estadoIcono := "☁️" ; Nublado parcial / completo
                colorClima := "E6E6E6" 
            } else if (codigoClima == 45 || codigoClima == 48) {
                estadoIcono := "🌫️" ; Niebla
                colorClima := "E6E6E6" 
            } else if (codigoClima >= 71 && codigoClima <= 77) || (codigoClima >= 85 && codigoClima <= 86) {
                estadoIcono := "❄️" ; Nieve o Granizo
                colorClima := "E0FFFF" 
            } else {
                ; Despejado / Sol (0)
                estadoIcono := (grados > 25) ? "🔥" : "☀️"
                colorClima := (grados > 25) ? "FFD700" : "FFF8DC"
            }
            
            ; Guardamos el resultado final real
            textoClimaBoton := grados "°C " estadoIcono
            
            ; Si la interfaz ya está creada, actualizamos el color de fondo en vivo
            if IsSet(btnEjecutar) {
                btnEjecutar.Opt("Background" colorClima)
                btnEjecutar.Redraw()
            }
        }
    } catch {
        ; Si falla internet, un valor por defecto sensato
        colorClima := "FFF8DC"
        textoClimaBoton := "18°C ☀️"
    }
}


; --- MIGRACIÓN INTELIGENTE ---
if (FileExist(rutaAntiguaEscritorio) && !FileExist(rutaExcel)) {
    try {
        ExcelApp := ComObject("Excel.Application")
        ExcelApp.Visible := false
        WbkViejo := ExcelApp.Workbooks.Open(rutaAntiguaEscritorio)
        ShtViejo := WbkViejo.Sheets(1)
        
        u := String(ShtViejo.Range("A1").Value)
        p := String(ShtViejo.Range("A2").Value)
        ms := ShtViejo.Range("A3").Value
        
        WbkViejo.Close(false)
        
        WbkNuevo := ExcelApp.Workbooks.Add()
        ShtNuevo := WbkNuevo.Sheets(1)
        ShtNuevo.Range("A1").Value := u
        ShtNuevo.Range("A2").Value := p
        ShtNuevo.Range("A3").Value := (ms != "" && IsNumber(ms)) ? Number(ms) : 500
        
        ExcelApp.DisplayAlerts := false
        WbkNuevo.SaveAs(rutaExcel)
        WbkNuevo.Close()
        ExcelApp.Quit()
        
        FileDelete(rutaAntiguaEscritorio)
        MsgBox("Se han migrado tus datos de acceso a 'Mis Documentos' correctamente.")
    } catch {
        try ExcelApp.Quit()
    }
}

; Ejecutar la primera lectura del clima
ObtenerColorYClima()

; --- TEMPORIZADOR DE ACTUALIZACIÓN DEL CLIMA ---
SetTimer(ObtenerColorYClima, 900000)

; 1. Crear la ventana flotante
miBotonFlotante := Gui("+AlwaysOnTop -Caption +ToolWindow +E0x08000000")
miBotonFlotante.BackColor := "0078D7"
miBotonFlotante.MarginX := 0
miBotonFlotante.MarginY := 0

; 2. Zona de arrastre
barraArrastre := miBotonFlotante.Add("Text", "w145 h15 Center cWhite Background0078D7", "© by Alfredo")
barraArrastre.SetFont("s7 W700", "Arial")
barraArrastre.OnEvent("Click", ArrastrarVentana)

; 3. Botón Principal
btnEjecutar := miBotonFlotante.Add("Text", "w120 h50 xp y+0 c002060 Background" colorClima " +Border +0x0200", textoClimaBoton)
btnEjecutar.SetFont("s11 W700") 
btnEjecutar.OnEvent("Click", ProcesarExcel)

; 4. Botón "@" Personalizado
btnConfig := miBotonFlotante.Add("Text", "w25 h50 x+0 Center cWhite Background0078D7 +Border +0x0200", "@")
btnConfig.SetFont("s10 W700")
btnConfig.OnEvent("Click", (*) => PedirDatosYModificarExcel())

miBotonFlotante.OnEvent("ContextMenu", CerrarApp)
miBotonFlotante.Show("x50 y50 NoActivate")


; --- CONFIGURACIÓN DE LA ANIMACIÓN DE REBOTE ---
Global espacios := 0       
Global direccion := 1     
Global maxEspacios := 5 

SetTimer(AnimarTextoLogate, 150)


; --- RESTO DE FUNCIONES ---

AnimarTextoLogate() {
    Global espacios, direccion, maxEspacios, textoClimaBoton
    if (espacios >= maxEspacios)
        direccion := -1
    else if (espacios <= 0)
        direccion := 1
    
    espacios += direccion
    cadenaEspacios := ""
    Loop espacios {
        cadenaEspacios .= " "
    }
    btnEjecutar.Text := cadenaEspacios textoClimaBoton
}

ArrastrarVentana(*) {
    PostMessage(0xA1, 2, , miBotonFlotante.Hwnd)
}

CerrarApp(*) {
    ExitApp()
}

ProcesarExcel(*) {
    if !FileExist(rutaExcel) {
        PedirDatosYModificarExcel()
        return
    }

    try {
        ExcelApp := ComObject("Excel.Application")
        ExcelApp.Visible := false
        Workbook := ExcelApp.Workbooks.Open(rutaExcel, , true)
        Sheet := Workbook.Sheets(1)
        
        valorA1 := String(Sheet.Range("A1").Value)
        valorA2 := String(Sheet.Range("A2").Value)
        pausaA3 := Sheet.Range("A3").Value
        
        Workbook.Close(false)
        ExcelApp.Quit()
        
        if !IsNumber(pausaA3) || pausaA3 == "" {
            pausaA3 := 500
        }
        
        ; Lógica para omitir el dominio con Shift[cite: 1]
        if GetKeyState("Shift", "P") {
            if InStr(valorA1, "@riojasalud.es") {
                valorA1 := StrReplace(valorA1, "@riojasalud.es", "")
            }
        }
        
        if (valorA1 != "" || valorA2 != "") {
            SendText(valorA1)
            Sleep(50)
            Send("{Tab}")
            Sleep(50)
            SendText(valorA2)
            Sleep(50)
            
            Send("{Enter}")
            Sleep(pausaA3)
            Send("{Enter}")
        }
    } 
    catch Error as err {
        MsgBox("Error al leer Excel: " err.Message)
    }
}

PedirDatosYModificarExcel() {
    usuarioPrevio := ""
    passwordPrevio := ""
    pausaPrevia := "500"

    if FileExist(rutaExcel) {
        try {
            ExcelApp := ComObject("Excel.Application")
            ExcelApp.Visible := false
            Workbook := ExcelApp.Workbooks.Open(rutaExcel, , true)
            Sheet := Workbook.Sheets(1)
            
            usuarioPrevio := String(Sheet.Range("A1").Value)
            passwordPrevio := String(Sheet.Range("A2").Value)
            
            valA3 := Sheet.Range("A3").Value
            if (valA3 != "" && IsNumber(valA3)) {
                pausaPrevia := String(valA3)
            }
            
            Workbook.Close(false)
            ExcelApp.Quit()
        } catch {
            usuarioPrevio := ""
            passwordPrevio := ""
            pausaPrevia := "1000"
        }
    }

    guiDatos := Gui("+AlwaysOnTop +ToolWindow", "Configuración de Acceso")
    
    guiDatos.Add("Text",, "Usuario (A1):")
    txtUser := guiDatos.Add("Edit", "w200", usuarioPrevio)
    
    guiDatos.Add("Text",, "Contraseña (A2):")
    txtPass := guiDatos.Add("Edit", "w165 Password", passwordPrevio)
    
    btnRevelar := guiDatos.Add("Button", "w30 h22 x+5 yp-1", "[ V ]")
    btnRevelar.OnEvent("Click", (*) => AlternarContrasena(txtPass, btnRevelar))
    
    guiDatos.Add("Text", "xm y+10", "Pausa (A3) en milisegundos:")
    txtPausa := guiDatos.Add("Edit", "w200 Number", pausaPrevia)
    
    btnSave := guiDatos.Add("Button", "Default w200 xm y+15", "Guardar datos")
    btnSave.OnEvent("Click", (*) => GuardarExcel(guiDatos, txtUser.Value, txtPass.Value, txtPausa.Value))
    guiDatos.Show()
}

AlternarContrasena(ctrlPass, ctrlBtn) {
    esOculto := DllCall("GetWindowLong", "Ptr", ctrlPass.Hwnd, "Int", -16) & 0x20
    
    if esOculto {
        ctrlPass.Opt("-Password")
        ctrlBtn.Text := "[ X ]"
    } else {
        ctrlPass.Opt("+Password")
        ctrlBtn.Text := "[ V ]"
    }
    ctrlPass.Redraw()
}

GuardarExcel(guiObj, u, p, ms) {
    if (u == "" || p == "") {
        MsgBox("Rellena usuario y contraseña")
        return
    }
    
    if (ms == "" || ms == "0") {
        ms := 500
    }

    try {
        app := ComObject("Excel.Application")
        
        if FileExist(rutaExcel) {
            bk := app.Workbooks.Open(rutaExcel)
        } else {
            bk := app.Workbooks.Add()
        }
        
        sh := bk.Sheets(1)
        sh.Range("A1").Value := u
        sh.Range("A2").Value := p
        sh.Range("A3").Value := Number(ms)
        
        app.DisplayAlerts := false 
        bk.SaveAs(rutaExcel)
        bk.Close()
        app.Quit()
        guiObj.Destroy()
        MsgBox("Datos guardados en 'Mis Documentos'.`nPausa configurada en: " ms " ms.")
    } catch Error as e {
        MsgBox("Error al acceder al archivo: " e.Message)
    }
}