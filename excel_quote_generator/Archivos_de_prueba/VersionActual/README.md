# Cotizador de seguros colectivos (Excel + VBA)

**Versión actual: 3.0**
Versión actualizada del proyecto, en la que se incorporan dos productos adicionales: Vida Grupo y Accidentes Personales, ampliando las funciones de procesamiento y generación de propuestas.
> **Todos los datos utilizados en este proyecto son ficticios.**

## Productos

| Producto | Tipo de negocio | Entrada | Salida |
| --- | --- | --- | --- |
| Gastos Médicos Mayores (GMM) | Renovación | Cotizador `.xlsm` y archivo de quinquenios | Excel por póliza |
| Vida Grupo (VG) | Renovación | Cotizador `.xlsm` y carpeta de listados | Excel por póliza |
| Accidentes Personales (AP) | Nuevo negocio, vigencia anual | Cotizador `.xlsx` y listado Pool `.xlsx` | PDF por póliza |

## Funcionalidades
- Identificación del producto, empresa, pool y periodo a partir del nombre de los archivos.
- Validación de los archivos seleccionados.
- Administración de parámetros y claves.
- Procesamiento de quinquenios y listados de asegurados.
- Generación individual y masiva de propuestas.
- Exportación de resultados en Excel y PDF.
- Compresión de propuestas en archivos ZIP para AP.
- Preparación de correos mediante Outlook.
- Registro de pólizas procesadas y omitidas.
- Almacenamiento de resultados en la carpeta Documentos.

## Generación de propuestas y correos
El procesamiento y la distribución de las propuestas varían según el producto seleccionado.

| Producto | Propuestas | Correo | Adjunto |
| --- | --- | --- | --- |
| GMM | Individuales | Por póliza | Excel |
| Vida Grupo | Individuales | Por póliza | Excel |
| AP | Individuales | Consolidado por pool | ZIP con los PDF generados |

Para GMM y Vida, los destinatarios se obtienen de `TablaCorreos` de acuerdo con la póliza procesada.
En Accidentes Personales, las propuestas se agrupan en un archivo ZIP y se prepara un único correo dirigido a la gerencia, con copia a los ejecutivos registrados en `TablaCorreo2`.
Los correos se muestran en Outlook para su revisión antes del envío.

## Requisitos

- Windows.
- Microsoft Excel de escritorio.
- Macros VBA habilitadas.
- Microsoft Outlook clásico de escritorio.
- Windows PowerShell para la compresión de archivos.

## Uso

1. Abrir `Cotizador.xlsm` y habilitar las macros.
2. Seleccionar el producto.
3. Seleccionar el cotizador y su archivo o carpeta de entrada.
4. Ejecutar el procesamiento.
5. Revisar las propuestas generadas en la carpeta Documentos.
6. Verificar los destinatarios y archivos adjuntos en Outlook.

## Nombres de archivo

Para el correcto funcionamiento de la herramienta, los archivos deben conservar una estructura de nombres que permita identificar la empresa, el pool y el periodo correspondiente.

| Producto | Cotizador | Entrada |
| --- | --- | --- |
| GMM | `COT_GMM_EMPR2_ABR27_V2.xlsm` | Archivo con la palabra `POOL`, número y mes |
| Vida Grupo | `COT_VG_EMPR1_Ene_27.xlsm` | Carpeta como `Pool 576 - Ene 2027` |
| AP | `COT_AP_EMPR4_27-28.xlsx` | `Pool 57 - 2027-2028.xlsx` |

Para Accidentes Personales se admiten años de dos o cuatro dígitos. A diferencia de GMM y Vida Grupo, no es necesario especificar un mes, ya que el procesamiento se realiza por vigencia anual.

## Configuración de parámetros

El archivo `Parametros.xlsx` contiene las equivalencias, claves y configuraciones utilizadas durante el procesamiento de los distintos productos.

Para la ejecución local, debe encontrarse en la carpeta `temp`, junto a la herramienta.

```text
VersionActual/
├── Cotizador.xlsm
└── temp/
    └── Parametros.xlsx
```

| Hoja | Descripción |
| --- | --- |
| `GMM` | Equivalencias entre empresas y pools de GMM. |
| `VIDA` | Equivalencias entre empresas y pools de Vida Grupo. |
| `AP` | Equivalencias entre empresas y pools de Accidentes Personales. |
| `Hoja2` | Claves de configuración. |

## Estructura de módulos

| Módulo | Descripción |
| --- | --- |
| `AppMod` | Control principal, apertura y validación de archivos. |
| `FuncionesAux` | Funciones auxiliares y administración de parámetros. |
| `FuncionQuinquenios` | Procesamiento de quinquenios para GMM. |
| `FuncionListados` | Procesamiento de listados para Vida Grupo. |
| `FuncionListadoAP` | Procesamiento de asegurados y generación de propuestas en PDF. |
| `ModCorreo` | Registro de propuestas, compresión de archivos y preparación de correos. |

## Versiones
### Versión 3.0
- Incorporación de Vida y Accidentes Personales.
- Actualización de la interfaz de selección de productos.
- Procesamiento de listados de asegurados.
- Compatibilidad con cotizadores en formato `.xlsx`.
- Validación de vigencias anuales para AP.
- Generación de propuestas en PDF.
- Compresión de archivos ZIP y preparación de correos consolidados.

## Archivos de prueba
Los archivos correspondientes a la versión actual se encuentran en:
`Archivos_de_prueba/VersionActual/`
Se incluyen cotizadores, quinquenios y listados con información ficticia para realizar pruebas de funcionamiento.

## Alcance
Proyecto personal desarrollado con fines académicos y de demostración técnica, como parte de mi portafolio.
Las tarifas, coberturas y resultados generados son ilustrativos y no representan propuestas comerciales de seguros reales.

## Autora
Ice Kuroba
