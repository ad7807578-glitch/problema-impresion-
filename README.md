# Problema de Paginación - C# WinForms

## Descripción del Problema
Aplicación Windows Forms en C# que imprime boletas desde Excel. 
El `PrintPreviewDialog` muestra los registros incorrectamente.

## Comportamiento Actual
- Registros se muestran de 2 en 2
- Se salta el primer registro
- 19 registros → solo 9-10 páginas

## Tecnologías
- C# .NET 8.0
- Windows Forms
- NPOI 2.7.5
- PdfiumViewer 2.13.0

## Cómo Reproducir el Problema
1. Clonar este repositorio
2. Abrir en Visual Studio 2022
3. Instalar paquetes NuGet:
   - NPOI
   - PdfiumViewer
4. Ejecutar la aplicación
5. Cargar archivo Excel de prueba
6. Hacer clic en "Imprimir Todo"

## Estructura del Excel de Prueba
- Columnas: Nombre, Grupo, Calificación, etc.
- 19 filas de datos
- Formato .xlsx

## Archivos Principales
- `Form1.cs` - Código principal con la lógica de impresión
- `Form1.Designer.cs` - Diseño del formulario