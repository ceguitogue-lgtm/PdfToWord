# PDF a Word - Convertidor

Aplicación de escritorio desarrollada en C# con Windows Forms que permite convertir archivos PDF a documentos de Word (.docx) de manera simple e intuitiva.

## 📋 Características

- ✅ Interfaz gráfica amigable y fácil de usar
- ✅ Conversión de PDF a Word (.docx)
- ✅ Extracción de texto y formato básico
- ✅ Indicador de estado de la conversión
- ✅ Selección de archivos mediante diálogo visual

## 🛠️ Requisitos Previos

- **.NET 10.0** o superior
- **Windows** (Sistema Operativo compatible con Windows Forms)
- **Visual Studio 2022** o superior (opcional, para desarrollo)

## 📦 Dependencias

El proyecto utiliza los siguientes paquetes NuGet:

- **PdfPig** v0.1.9 - Librería para leer y extraer contenido de archivos PDF
- **DocumentFormat.OpenXml** v3.2.0 - Librería para crear y manipular archivos Office Open XML (Word)

## 🚀 Instalación

1. Clonar o descargar el repositorio
2. Abrir la solución en Visual Studio:
   ```bash
   PdfToWord.sln
   ```
3. Restaurar las dependencias NuGet:
   ```bash
   dotnet restore
   ```

## 💻 Compilación

### Desde Visual Studio
1. Abrir la solución en Visual Studio 2022
2. Hacer clic en **Compilar** → **Compilar solución** (o presionar Ctrl+Shift+B)

### Desde línea de comandos
```bash
dotnet build
```

## ▶️ Ejecución

### Desde Visual Studio
1. Presionar **F5** o hacer clic en el botón **Iniciar**

### Desde línea de comandos
```bash
dotnet run
```

### Ejecutable compilado
Buscar el archivo ejecutable en:
```
bin/Debug/net10.0-windows/PdfToWord.exe
```

## 📖 Uso

1. **Seleccionar archivo PDF**
   - Hacer clic en el botón "Seleccionar"
   - Navegar a la ubicación del archivo PDF deseado
   - Confirmar la selección

2. **Convertir a Word**
   - Hacer clic en el botón "Convertir"
   - Esperar a que se complete la conversión
   - Se mostrará un mensaje de estado

3. **Guardar documento Word**
   - El archivo .docx se guardará en la ubicación especificada
   - El estado indicará que la conversión fue exitosa

## 📁 Estructura del Proyecto

```
PdfToWord/
├── Program.cs              # Punto de entrada de la aplicación
├── Form1.cs               # Formulario principal y lógica de conversión
├── PdfToWord.csproj       # Configuración del proyecto
├── PdfToWord.sln          # Solución de Visual Studio
├── bin/                   # Archivos compilados
├── obj/                   # Archivos de compilación intermedia
└── publish/               # Salida de publicación
```

## 🔧 Desarrollo

### Estructura del Código

**Program.cs**: Punto de entrada de la aplicación
- Inicializa la configuración de la aplicación
- Ejecuta el formulario principal

**Form1.cs**: Componente principal
- Interfaz gráfica con Windows Forms
- Lógica de conversión PDF a Word
- Manejo de eventos de usuario

## 📝 Notas Técnicas

- La aplicación utiliza **PdfPig** para analizar y extraer contenido de archivos PDF
- Los documentos Word se generan usando el formato **OpenXML**
- La interfaz de usuario está construida con **Windows Forms**
- Compatible con **.NET 10.0** para Windows

## 🐛 Solución de Problemas

| Problema | Solución |
|----------|----------|
| "PdfPig no encontrado" | Ejecutar `dotnet restore` para instalar las dependencias |
| Error al abrir archivos | Verificar que el archivo PDF sea válido y no esté corrupto |
| La ventana no aparece | Asegurar que el sistema operativo es Windows |

## 📄 Licencia

Este proyecto es de uso personal. 

## 👤 Autor

Desarrollado como aplicación de escritorio para conversión de documentos.