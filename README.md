# Aerolíneas

Aplicación de escritorio (WPF) para gestionar las reservas de pasajeros de compañías aéreas de todo el mundo.
Los datos se guardan en un Excel (`basededatos.xlsx`) que hace de base de datos.

## Funciones

- Alta de pasajeros: compañía aérea, país de origen y destino, fechas de llegada y salida, datos de contacto y clase business.
- Validación de los datos (email, teléfono, llegada en el futuro, salida después de la llegada, países distintos…).
- Listado de pasajeros con filtros por compañía, país de origen y país de destino, y buscador por nombre o email. Se quitan todos a la vez con **Quitar filtros**.
- Edición de los pasajeros en la propia tabla, con el botón **Guardar cambios** (se validan igual que en el formulario).
- Eliminación de pasajeros con confirmación (los Id se renumeran automáticamente).
- Exportación a CSV de los pasajeros que se ven en la tabla (respeta los filtros y el orden).
- Atajos en la ventana de pasajeros: **F5** actualiza la tabla y **Ctrl + S** guarda los cambios.

## Tecnologías

- C# con **.NET 11** y **WPF**
- Microsoft Office Interop Excel (requiere **Microsoft Excel** instalado)
- Visual Studio 2026

## Estructura del Excel

| Hoja        | Contenido                                                                 |
|-------------|---------------------------------------------------------------------------|
| `clientes`  | `id`, `compania`, `paisOrigen`, `paisDestino`, `fechaHoraLlegada`, `fechaHoraSalida`, `nombre`, `emailContacto`, `telefonoContacto`, `claseBusiness` |
| `companias` | `Id`, `Descripcion`                                                       |
| `paises`    | `Id`, `Descripcion`                                                       |

## Cómo empezar

1. Clona el repositorio:
   ```bash
   git clone https://github.com/zoriv/aerolineas.git
   ```
2. Abre `Aerolineas.slnx` con Visual Studio 2026.
3. Pulsa **F5** para compilar y ejecutar.

La aplicación busca `basededatos.xlsx` automáticamente subiendo carpetas desde el ejecutable, así que no hace falta cambiar ninguna ruta.

Antes de cada cambio se guarda una copia en `basededatos.copia.xlsx`. Para deshacer el último cambio, cierra la aplicación y pon esa copia en lugar de `basededatos.xlsx`.

> **Ojo:** cierra `basededatos.xlsx` en Excel antes de guardar o eliminar pasajeros; si está abierto, la aplicación te avisará y no guardará nada.
