# AutoStock

**AutoStock** es una aplicación embebida de Shopify desarrollada con **React Router**, **TypeScript**, **Prisma** y la **GraphQL Admin API de Shopify** para automatizar la sincronización masiva de inventario y precios por SKU desde archivos CSV o Google Sheets.

Diseñada para comerciantes de Shopify que gestionan catálogos multicanal o listas de precios de proveedores, AutoStock elimina la edición manual vinculando directamente los registros de tus hojas de cálculo con las variantes de producto y aplicando actualizaciones validadas en lote.

---

## Características principales

- **Coincidencia de variantes por SKU:** Mapea filas externas (`SKU`, `precio`, `cantidad`) directamente contra las variantes de producto en Shopify, manejando de forma segura SKUs vacíos, inexistentes o duplicados sin corromper el catálogo.
- **Sincronización masiva de precios y stock:** Actualiza precios de variantes (`productVariantsBulkUpdate`) y cantidades disponibles por ubicación (`inventorySetOnHandQuantities`) mediante la GraphQL Admin API de Shopify.
- **Experiencia embebida en Shopify Admin:** Funciona de forma nativa dentro del panel de administración de Shopify usando App Bridge y Polaris Web Components.
- **Historial y auditoría de ejecuciones:** Guarda cada sincronización, marcas de tiempo y el reporte detallado por SKU utilizando Prisma para una trazabilidad operativa completa.

---

## Stack tecnológico

- **Framework:** [React Router](https://reactrouter.com/) (Plantilla oficial de Shopify App)
- **Lenguaje:** TypeScript
- **Interfaz y SDK embebido:** Shopify Polaris Web Components y App Bridge
- **API:** Shopify GraphQL Admin API (`2026-10`)
- **Base de datos y ORM:** Prisma (SQLite en desarrollo local)
- **Herramientas:** Shopify CLI y Vite

---

## Permisos (Scopes) requeridos

AutoStock solicita el conjunto mínimo de permisos necesarios para consultar el catálogo, resolver ubicaciones de inventario y actualizar precios y cantidades:

- `read_products` — Consultar variantes de producto y buscar SKUs existentes.
- `write_products` — Actualizar precios de variantes en lote.
- `read_inventory` — Obtener IDs de `inventoryItem` y registros de stock actuales.
- `write_inventory` — Establecer nuevas cantidades de inventario disponible (*on-hand*).
- `read_locations` — Identificar ubicaciones activas de la tienda para asignar inventario.

---

## Configuración para desarrollo local

### Prerrequisitos
- Node.js (v20+ recomendado)
- Cuenta de [Shopify Partners](https://partners.shopify.com/) con autenticación en dos pasos o clave de acceso (*Passkey*) activa
- Una tienda de desarrollo (*Development Store*) en Shopify para pruebas

### Instalación y ejecución

1. **Clonar el repositorio e instalar dependencias:**
   ```bash
   git clone [https://github.com/](https://github.com/)<tu-usuario>/auto-stock.git
   cd auto-stock
   npm install