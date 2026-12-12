import { useAppBridge } from "@shopify/app-bridge-react";
import { boundary } from "@shopify/shopify-app-react-router/server";
import { randomUUID } from "node:crypto";
import { useEffect, useMemo, useRef, useState } from "react";
import type {
  ActionFunctionArgs,
  HeadersFunction,
  LoaderFunctionArgs,
} from "react-router";
import { useFetcher, useLoaderData } from "react-router";
import readXlsxFile from "read-excel-file/browser";
import { authenticate } from "../shopify.server";
import "../styles/autostock.css";

interface StoreLocation {
  id: string;
  name: string;
  assignedVariantCount: number;
  variantCountIsExact: boolean;
}

interface ParsedRow {
  lineNumber: number;
  sku: string;
  price: string | null;
  quantity: number | null;
  parseError?: string;
}

interface VariantMatch {
  variantId: string;
  variantTitle: string;
  productId: string;
  productTitle: string;
  sku: string | null;
  currentPrice: string;
  inventoryItemId: string | null;
  hasInventoryLevelInLocation: boolean;
  currentOnHandQuantity: number;
}

interface SyncItemResult {
  lineNumber: number;
  sku: string;
  status:
    | "ready"
    | "updated"
    | "not_found"
    | "duplicate_sku"
    | "invalid_row"
    | "error";
  message: string;
  oldPrice?: string;
  newPrice?: string | null;
  newQuantity?: number | null;
  productTitle?: string;
}

interface ActionResult {
  mode: "preview" | "sync";
  locationName?: string;
  summary: {
    totalRows: number;
    matchedOrUpdated: number;
    notFound: number;
    duplicates: number;
    invalidOrErrors: number;
  };
  results: SyncItemResult[];
  fatalError?: string;
}

const SAMPLE_CSV = `SKU-001, 56.90, 25
SKU-002, 119.00, 10
SKU-NO-EXISTE, 19.99, 5`;
const CSV_EXAMPLE = `SKU,Precio,Cantidad
SKU-001,56.90,25`;
const MAX_UPLOAD_SIZE = 20 * 1024 * 1024;

function formatPrice(value: string, currencyCode: string): string {
  return new Intl.NumberFormat("es-MX", {
    style: "currency",
    currency: currencyCode,
  }).format(Number(value));
}

function getPriceChangePercent(
  oldPrice: string | undefined,
  newPrice: string | null | undefined,
): string | null {
  if (oldPrice === undefined || newPrice == null || Number(oldPrice) === 0) {
    return null;
  }
  const percent =
    ((Number(newPrice) - Number(oldPrice)) / Number(oldPrice)) * 100;
  return `${percent > 0 ? "+" : ""}${Math.round(percent)}%`;
}

function parseRowsInput(rawText: string): ParsedRow[] {
  const lines = rawText
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter((line) => line.length > 0);

  return lines.map((line, index) => {
    const lineNumber = index + 1;
    const parts = line.split(/[,;\t]/).map((p) => p.trim());

    if (lineNumber === 1 && parts[0]?.toLowerCase() === "sku") {
      return {
        lineNumber,
        sku: "",
        price: null,
        quantity: null,
        parseError: "Encabezado omitido",
      };
    }

    const sku = parts[0] ?? "";
    const rawPrice = parts[1] ?? "";
    const rawQty = parts[2] ?? "";

    if (!sku) {
      return {
        lineNumber,
        sku: "",
        price: null,
        quantity: null,
        parseError: "Fila sin SKU (Shopify no asigna SKU automáticamente).",
      };
    }

    let normalizedPrice: string | null = null;
    if (rawPrice !== "") {
      const cleanedPrice = rawPrice.replace(/[^0-9.,-]/g, "").replace(",", ".");
      const numericPrice = Number(cleanedPrice);
      if (Number.isNaN(numericPrice) || numericPrice < 0) {
        return {
          lineNumber,
          sku,
          price: null,
          quantity: null,
          parseError: `Precio inválido: "${rawPrice}"`,
        };
      }
      normalizedPrice = numericPrice.toFixed(2);
    }

    let normalizedQty: number | null = null;
    if (rawQty !== "") {
      const numericQty = Number(rawQty);
      if (!Number.isInteger(numericQty) || numericQty < 0) {
        return {
          lineNumber,
          sku,
          price: null,
          quantity: null,
          parseError: `Cantidad entera inválida: "${rawQty}"`,
        };
      }
      normalizedQty = numericQty;
    }

    if (normalizedPrice === null && normalizedQty === null) {
      return {
        lineNumber,
        sku,
        price: null,
        quantity: null,
        parseError: "Debes indicar al menos un precio o una cantidad.",
      };
    }

    return {
      lineNumber,
      sku,
      price: normalizedPrice,
      quantity: normalizedQty,
    };
  });
}

type ActiveStoreLocation = Pick<StoreLocation, "id" | "name">;

async function fetchLocations(
  admin: Awaited<ReturnType<typeof authenticate.admin>>["admin"],
): Promise<ActiveStoreLocation[]> {
  const locRes = await admin.graphql(`#graphql
    query AutoStockLocations {
      locations(first: 20) {
        nodes {
          id
          name
        }
      }
    }
  `);
  const locJson = await locRes.json();
  return locJson?.data?.locations?.nodes ?? [];
}

async function fetchLocationsWithInventoryCounts(
  admin: Awaited<ReturnType<typeof authenticate.admin>>["admin"],
): Promise<StoreLocation[]> {
  const locations = await fetchLocations(admin);
  if (locations.length === 0) return [];

  const countFields = locations.map((location, index) => {
    const numericId = location.id.match(/\/(\d+)$/)?.[1];
    if (!numericId) {
      throw new Error(`ID de ubicación Shopify inválido: ${location.id}`);
    }

    return `location${index}: productVariantsCount(query: "location_id:${numericId}", limit: 10000) {
      count
      precision
    }`;
  });
  const countsResponse = await admin.graphql(
    `#graphql
      query AutoStockLocationVariantCounts {
        ${countFields.join("\n")}
      }
    `,
  );
  const countsJson = (await countsResponse.json()) as {
    data?: Record<string, { count: number; precision: string }>;
    errors?: Array<{ message: string }>;
  };
  if (countsJson?.errors?.length) {
    throw new Error(
      countsJson.errors
        .map((error: { message: string }) => error.message)
        .join("; "),
    );
  }

  return locations.map((location, index) => {
    const countResult = countsJson.data?.[`location${index}`];
    if (!countResult || typeof countResult.count !== "number") {
      throw new Error(
        `No se pudo obtener el total de variantes para ${location.name}.`,
      );
    }
    return {
      ...location,
      assignedVariantCount: countResult.count,
      variantCountIsExact: countResult.precision === "EXACT",
    };
  });
}

async function fetchAllVariantsBySku(
  admin: Awaited<ReturnType<typeof authenticate.admin>>["admin"],
  targetSkus: string[],
  locationId: string,
): Promise<Map<string, VariantMatch[]>> {
  const map = new Map<string, VariantMatch[]>();
  const uniqueSkus = Array.from(new Set(targetSkus.map((s) => s.toLowerCase())));

  for (const skuKey of uniqueSkus) {
    map.set(skuKey, []);
  }

  let hasNextPage = true;
  let cursor: string | null = null;

  while (hasNextPage) {
    const queryResponse: Response = await admin.graphql(
      `#graphql
        query AutoStockVariants($first: Int!, $after: String) {
          productVariants(first: $first, after: $after) {
            pageInfo {
              hasNextPage
              endCursor
            }
            nodes {
              id
              title
              sku
              price
              inventoryItem {
                id
                inventoryLevels(first: 20) {
                  nodes {
                    location {
                      id
                    }
                    quantities(names: ["available"]) {
                      name
                      quantity
                    }
                  }
                }
              }
              product {
                id
                title
              }
            }
          }
        }`,
      {
        variables: {
          first: 100,
          after: cursor,
        },
      },
    );

    const json = await queryResponse.json();
    const variantsConnection = json?.data?.productVariants;
    const nodes = variantsConnection?.nodes ?? [];

    for (const node of nodes) {
      const nodeSku =
        typeof node.sku === "string" ? node.sku.trim().toLowerCase() : "";
      if (!nodeSku || !map.has(nodeSku)) {
        continue;
      }

      const levels = node.inventoryItem?.inventoryLevels?.nodes ?? [];
      const matchingLevel = levels.find(
        (lvl: { location?: { id?: string } }) => lvl.location?.id === locationId,
      );

      const hasInventoryLevelInLocation = Boolean(matchingLevel);
      const availableQty =
        matchingLevel?.quantities?.find(
          (q: { name: string; quantity: number }) => q.name === "available",
        )?.quantity ?? 0;

      map.get(nodeSku)!.push({
        variantId: node.id,
        variantTitle: node.title,
        productId: node.product.id,
        productTitle: node.product.title,
        sku: node.sku,
        currentPrice: String(node.price),
        inventoryItemId: node.inventoryItem?.id ?? null,
        hasInventoryLevelInLocation,
        currentOnHandQuantity: Number(availableQty),
      });
    }

    hasNextPage = Boolean(variantsConnection?.pageInfo?.hasNextPage);
    cursor = variantsConnection?.pageInfo?.endCursor ?? null;
  }

  return map;
}

export const loader = async ({ request }: LoaderFunctionArgs) => {
  const { admin } = await authenticate.admin(request);
  const [locations, shopResponse] = await Promise.all([
    fetchLocationsWithInventoryCounts(admin),
    admin.graphql(`#graphql
      query AutoStockShopCurrency {
        shop {
          currencyCode
        }
      }
    `),
  ]);
  const shopJson = await shopResponse.json();
  const currencyCode = shopJson?.data?.shop?.currencyCode;
  if (typeof currencyCode !== "string") {
    throw new Error("No se pudo obtener la moneda configurada en Shopify.");
  }

  const defaultLocation =
    locations.find((loc) => loc.name.toLowerCase() === "shop location") ??
    locations[0] ??
    null;

  return {
    locations,
    defaultLocationId: defaultLocation?.id ?? "",
    currencyCode,
  };
};

export const action = async ({
  request,
}: ActionFunctionArgs): Promise<ActionResult> => {
  const { admin } = await authenticate.admin(request);
  const formData = await request.formData();

  const rawCsv = String(formData.get("csvInput") ?? "");
  const selectedLocationId = String(formData.get("locationId") ?? "");
  const mode = formData.get("mode") === "sync" ? "sync" : "preview";

  const locations = await fetchLocations(admin);
  const location =
    locations.find((loc) => loc.id === selectedLocationId) ??
    locations.find((loc) => loc.name.toLowerCase() === "shop location") ??
    locations[0];

  if (!location?.id) {
    return {
      mode,
      summary: {
        totalRows: 0,
        matchedOrUpdated: 0,
        notFound: 0,
        duplicates: 0,
        invalidOrErrors: 1,
      },
      results: [],
      fatalError:
        "No se encontró una ubicación activa en la tienda para asignar inventario.",
    };
  }

  const parsedRows = parseRowsInput(rawCsv).filter(
    (r) => r.parseError !== "Encabezado omitido",
  );

  const validSkus = parsedRows
    .filter((r) => !r.parseError && r.sku)
    .map((r) => r.sku);

  const variantMap = await fetchAllVariantsBySku(admin, validSkus, location.id);

  const results: SyncItemResult[] = [];
  const priceUpdatesByProduct = new Map<
    string,
    { productId: string; variants: Array<{ id: string; price: string }> }
  >();
  const inventoryQuantities: Array<{
    inventoryItemId: string;
    locationId: string;
    quantity: number;
    changeFromQuantity: number;
  }> = [];
  const itemsToActivate: string[] = [];

  for (const row of parsedRows) {
    if (row.parseError) {
      results.push({
        lineNumber: row.lineNumber,
        sku: row.sku || "(vacío)",
        status: "invalid_row",
        message: row.parseError,
      });
      continue;
    }

    const matches = variantMap.get(row.sku.toLowerCase()) ?? [];

    if (matches.length === 0) {
      results.push({
        lineNumber: row.lineNumber,
        sku: row.sku,
        status: "not_found",
        message: "No existe ninguna variante con este SKU en Shopify.",
      });
      continue;
    }

    if (matches.length > 1) {
      results.push({
        lineNumber: row.lineNumber,
        sku: row.sku,
        status: "duplicate_sku",
        message: `SKU duplicado en ${matches.length} variantes. Omitido por seguridad para evitar sobrescritura ambigua.`,
      });
      continue;
    }

    const variant = matches[0]!;

    if (row.price !== null) {
      const existingGroup = priceUpdatesByProduct.get(variant.productId) ?? {
        productId: variant.productId,
        variants: [],
      };
      existingGroup.variants.push({
        id: variant.variantId,
        price: row.price,
      });
      priceUpdatesByProduct.set(variant.productId, existingGroup);
    }

    if (row.quantity !== null) {
      if (!variant.inventoryItemId) {
        results.push({
          lineNumber: row.lineNumber,
          sku: row.sku,
          status: "error",
          message: "La variante no tiene inventoryItem asociado.",
          productTitle: variant.productTitle,
        });
        continue;
      }

      if (!variant.hasInventoryLevelInLocation) {
        itemsToActivate.push(variant.inventoryItemId);
      }

      inventoryQuantities.push({
        inventoryItemId: variant.inventoryItemId,
        locationId: location.id,
        quantity: row.quantity,
        changeFromQuantity: variant.currentOnHandQuantity,
      });
    }

    results.push({
      lineNumber: row.lineNumber,
      sku: row.sku,
      status: mode === "preview" ? "ready" : "updated",
      message:
        mode === "preview"
          ? `Listo en ${location.name}`
          : `Actualizado en ${location.name}`,
      oldPrice: variant.currentPrice,
      newPrice: row.price,
      newQuantity: row.quantity,
      productTitle: variant.productTitle,
    });
  }

  if (mode === "sync") {
    for (const group of priceUpdatesByProduct.values()) {
      const priceMutation = await admin.graphql(
        `#graphql
          mutation AutoStockBulkUpdatePrice($productId: ID!, $variants: [ProductVariantsBulkInput!]!) {
            productVariantsBulkUpdate(productId: $productId, variants: $variants) {
              productVariants {
                id
                price
              }
              userErrors {
                field
                message
              }
            }
          }`,
        {
          variables: {
            productId: group.productId,
            variants: group.variants,
          },
        },
      );
      const priceJson = await priceMutation.json();
      const userErrors =
        priceJson?.data?.productVariantsBulkUpdate?.userErrors ?? [];

      if (userErrors.length > 0) {
        const errMsg = userErrors
          .map((e: { message: string }) => e.message)
          .join("; ");
        for (const v of group.variants) {
          const item = results.find(
            (r) =>
              r.status === "updated" &&
              variantMap.get(r.sku.toLowerCase())?.[0]?.variantId === v.id,
          );
          if (item) {
            item.status = "error";
            item.message = `Error de precio: ${errMsg}`;
          }
        }
      }
    }

    const uniqueActivateIds = Array.from(new Set(itemsToActivate));
    for (const inventoryItemId of uniqueActivateIds) {
      await admin.graphql(
        `#graphql
          mutation AutoStockActivateInventory($inventoryItemId: ID!, $locationId: ID!) {
            inventoryActivate(inventoryItemId: $inventoryItemId, locationId: $locationId) {
              inventoryLevel {
                id
              }
              userErrors {
                field
                message
              }
            }
          }`,
        {
          variables: {
            inventoryItemId,
            locationId: location.id,
          },
        },
      );
    }

    if (inventoryQuantities.length > 0) {
      const idempotencyKey = randomUUID();

      const invMutation = await admin.graphql(
        `#graphql
          mutation AutoStockSetOnHand(
            $input: InventorySetOnHandQuantitiesInput!
            $idempotencyKey: String!
          ) {
            inventorySetOnHandQuantities(input: $input)
              @idempotent(key: $idempotencyKey) {
              inventoryAdjustmentGroup {
                reason
              }
              userErrors {
                field
                message
              }
            }
          }`,
        {
          variables: {
            idempotencyKey,
            input: {
              reason: "correction",
              setQuantities: inventoryQuantities,
            },
          },
        },
      );
      const invJson = await invMutation.json();
      const invErrors =
        invJson?.data?.inventorySetOnHandQuantities?.userErrors ?? [];

      if (invErrors.length > 0) {
        const errMsg = invErrors
          .map((e: { message: string }) => e.message)
          .join("; ");
        for (const item of results) {
          if (item.newQuantity !== null && item.status === "updated") {
            item.status = "error";
            item.message = `Error de inventario: ${errMsg}`;
          }
        }
      }
    }
  }

  const summary = {
    totalRows: results.length,
    matchedOrUpdated: results.filter(
      (r) => r.status === "ready" || r.status === "updated",
    ).length,
    notFound: results.filter((r) => r.status === "not_found").length,
    duplicates: results.filter((r) => r.status === "duplicate_sku").length,
    invalidOrErrors: results.filter(
      (r) => r.status === "invalid_row" || r.status === "error",
    ).length,
  };

  return {
    mode,
    locationName: location.name,
    summary,
    results,
  };
};

export default function Index() {
  const { locations, defaultLocationId, currencyCode } =
    useLoaderData<typeof loader>();
  const fetcher = useFetcher<typeof action>();
  const shopify = useAppBridge();
  const fileInputRef = useRef<HTMLInputElement>(null);

  const [csvInput, setCsvInput] = useState(SAMPLE_CSV);
  const [selectedLocationId, setSelectedLocationId] =
    useState(defaultLocationId);
  const [fileName, setFileName] = useState("");
  const [isDragging, setIsDragging] = useState(false);
  const [statusFilter, setStatusFilter] = useState<
    "all" | "ready" | "issues"
  >("all");
  const [previewSnapshot, setPreviewSnapshot] = useState<{
    csvInput: string;
    locationId: string;
  } | null>(null);

  const isSubmitting = ["loading", "submitting"].includes(fetcher.state);
  const data = fetcher.data;
  const parsedRows = useMemo(
    () =>
      parseRowsInput(csvInput).filter(
        (row) => row.parseError !== "Encabezado omitido",
      ),
    [csvInput],
  );
  const validRowCount = parsedRows.filter((row) => !row.parseError).length;
  const invalidRowCount = parsedRows.length - validRowCount;
  const canApply =
    data?.mode === "preview" &&
    !data.fatalError &&
    parsedRows.length > 0 &&
    previewSnapshot?.csvInput === csvInput &&
    previewSnapshot.locationId === selectedLocationId;

  useEffect(() => {
    if (!data) return;
    if (data.fatalError) {
      shopify.toast.show(data.fatalError, { isError: true });
      return;
    }
    if (data.mode === "sync") {
      shopify.toast.show(
        `Sincronización completada en ${data.locationName}: ${data.summary.matchedOrUpdated} SKU(s) procesados.`,
      );
    } else {
      shopify.toast.show(
        `Vista previa lista para ${data.locationName}: ${data.summary.matchedOrUpdated} SKU(s) coincidentes.`,
      );
    }
  }, [data, shopify]);

  const loadFile = async (file: File) => {
    if (!/\.(csv|txt|xlsx)$/i.test(file.name)) {
      shopify.toast.show("Selecciona un archivo CSV, TXT o XLSX.", {
        isError: true,
      });
      return;
    }
    if (file.size > MAX_UPLOAD_SIZE) {
      shopify.toast.show("El archivo supera el límite de 20 MB.", {
        isError: true,
      });
      return;
    }

    try {
      let content: string;
      if (/\.xlsx$/i.test(file.name)) {
        const [firstSheet] = await readXlsxFile(file);
        content = (firstSheet?.data ?? [])
          .map((row) =>
            row
              .map((cell) => String(cell ?? "").replace(/[\t\r\n]/g, " "))
              .join("\t"),
          )
          .join("\n");
      } else {
        content = await file.text();
      }
      setCsvInput(content);
      setFileName(file.name);
      setPreviewSnapshot(null);
    } catch {
      shopify.toast.show(
        "No se pudo leer el archivo. Verifica que sea un CSV, TXT o XLSX válido.",
        { isError: true },
      );
    }
  };

  const handleFileSelection = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.currentTarget.files?.[0];
    if (file) void loadFile(file);
    event.currentTarget.value = "";
  };

  const handleFileDrop = (event: React.DragEvent<HTMLDivElement>) => {
    event.preventDefault();
    setIsDragging(false);
    const file = event.dataTransfer.files[0];
    if (file) void loadFile(file);
  };

  const runAction = (mode: "preview" | "sync") => {
    if (mode === "sync" && !canApply) return;
    if (mode === "preview") {
      setPreviewSnapshot({ csvInput, locationId: selectedLocationId });
    }

    const formData = new FormData();
    formData.set("csvInput", csvInput);
    formData.set("locationId", selectedLocationId);
    formData.set("mode", mode);
    fetcher.submit(formData, { method: "POST" });
  };

  const downloadTemplate = () => {
    const blob = new Blob(["SKU,Precio,Cantidad\r\n"], {
      type: "text/csv;charset=utf-8",
    });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = "autostock-plantilla.csv";
    link.click();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  };

  const copyExample = async () => {
    try {
      await navigator.clipboard.writeText(CSV_EXAMPLE);
      shopify.toast.show("Ejemplo copiado al portapapeles.");
    } catch {
      shopify.toast.show("No se pudo copiar. Selecciona el ejemplo manualmente.", {
        isError: true,
      });
    }
  };

  const statusPresentation: Record<
    SyncItemResult["status"],
    { label: string; tone: "success" | "warning" | "critical" }
  > = {
    ready: { label: "Listo para aplicar", tone: "success" },
    updated: { label: "Actualizado", tone: "success" },
    not_found: { label: "No encontrado", tone: "critical" },
    duplicate_sku: { label: "SKU duplicado", tone: "warning" },
    invalid_row: { label: "Fila inválida", tone: "critical" },
    error: { label: "Error", tone: "critical" },
  };
  const filteredResults =
    data?.results.filter(
      (item) =>
        statusFilter === "all" ||
        (statusFilter === "ready" &&
          (item.status === "ready" || item.status === "updated")) ||
        (statusFilter === "issues" &&
          item.status !== "ready" &&
          item.status !== "updated"),
    ) ?? [];
  const readyCount =
    data?.summary.matchedOrUpdated ?? (data ? 0 : validRowCount);
  const skippedCount = data
    ? data.summary.notFound +
      data.summary.duplicates +
      data.summary.invalidOrErrors
    : invalidRowCount;
  const selectedLocation = locations.find(
    (location) => location.id === selectedLocationId,
  );
  const selectedLocationCount = selectedLocation
    ? selectedLocation.variantCountIsExact
      ? selectedLocation.assignedVariantCount.toLocaleString("es-MX")
      : "10,000+"
    : null;

  return (
    <div className="autostock-app">
      <header className="autostock-topbar">
        <div className="autostock-topbar-inner">
          <div className="autostock-brand">
            <span className="autostock-logo" aria-hidden="true">
              <svg viewBox="0 0 32 32" fill="none">
                <path
                  d="m16 3 12 6.7v12.6L16 29 4 22.3V9.7L16 3Z"
                  fill="url(#autostock-logo-gradient)"
                />
                <path
                  d="m16 8 7.3 4v8L16 24l-7.3-4v-8L16 8Z"
                  stroke="white"
                  strokeWidth="1.5"
                />
                <path d="m8.7 12 7.3 4 7.3-4M16 16v8" stroke="white" strokeWidth="1.5" />
                <defs>
                  <linearGradient id="autostock-logo-gradient" x1="4" x2="28" y1="3" y2="29">
                    <stop stopColor="#6366F1" />
                    <stop offset="1" stopColor="#A855F7" />
                  </linearGradient>
                </defs>
              </svg>
            </span>
            <h1>AutoStock — Sincronización por SKU</h1>
            <span className="autostock-live-badge">
              <span aria-hidden="true" />
              v2.1 · Conectado a Shopify
            </span>
          </div>
          <div className="autostock-topbar-actions">
            <button
              className="autostock-button autostock-button-header-secondary"
              type="button"
              onClick={downloadTemplate}
            >
              <svg viewBox="0 0 20 20" fill="none" aria-hidden="true">
                <path d="M10 2.5v9m0 0 3.5-3.5M10 11.5 6.5 8M3.5 13v3.5h13V13" />
              </svg>
              Descargar plantilla (.csv)
            </button>
            <button
              className="autostock-button autostock-button-header-primary"
              type="button"
              onClick={() => runAction(canApply ? "sync" : "preview")}
              disabled={isSubmitting || !selectedLocationId || !parsedRows.length}
            >
              <svg viewBox="0 0 20 20" fill="none" aria-hidden="true">
                <path d="M16.5 8a6.6 6.6 0 0 0-11.8-2L3 8m0 0V4.5M3 8h3.5M3.5 12a6.6 6.6 0 0 0 11.8 2L17 12m0 0v3.5m0-3.5h-3.5" />
              </svg>
              {isSubmitting ? "Sincronizando..." : "Sincronizar catálogo"}
            </button>
          </div>
        </div>
      </header>

      <main className="autostock-page">
      <div className="autostock-dashboard">
        {data && (
          <div
            className={`autostock-action-banner${data.fatalError ? " is-error" : ""}`}
            role={data.fatalError ? "alert" : "status"}
          >
            <span className="autostock-banner-icon" aria-hidden="true">
              {data.fatalError ? "!" : "✓"}
            </span>
            <span>
              {data.fatalError
                ? data.fatalError
                : data.mode === "sync"
                  ? `Sincronización completada: ${data.summary.matchedOrUpdated} SKUs actualizados en ${data.locationName}, ${data.summary.totalRows - data.summary.matchedOrUpdated} omitidos.`
                  : `Sincronización lista: ${data.summary.matchedOrUpdated} SKUs validados en ${data.locationName}, ${data.summary.totalRows - data.summary.matchedOrUpdated} omitidos.`}
            </span>
          </div>
        )}
        <div className="autostock-dashboard-grid">
          <div className="autostock-main-column">
            <section className="autostock-panel">
              <header className="autostock-panel-header">
                <div>
                  <h2>1. Ubicación y archivo CSV</h2>
                  <p>Selecciona dónde aplicar el inventario y carga tus datos.</p>
                </div>
              </header>

              <div className="autostock-field-grid">
                <div className="autostock-field">
                  <label className="autostock-label" htmlFor="autostock-location-select">
                    <span className="autostock-label-icon" aria-hidden="true">⌖</span>
                    Ubicación de inventario
                  </label>
                  <select
                    id="autostock-location-select"
                    className="autostock-control"
                    value={selectedLocationId}
                    onChange={(event) =>
                      setSelectedLocationId(event.target.value)
                    }
                    disabled={locations.length === 0}
                  >
                    {locations.map((loc: StoreLocation) => (
                      <option key={loc.id} value={loc.id}>
                        {loc.name.toLowerCase() === "shop location"
                          ? `${loc.name} (Principal)`
                          : loc.name}
                      </option>
                    ))}
                  </select>
                  {selectedLocation && (
                    <span className="autostock-location-meta">
                      <span aria-hidden="true" />
                      Ubicación activa · {selectedLocationCount} variantes asignadas
                    </span>
                  )}
                </div>

                <div className="autostock-field">
                  <span className="autostock-label">Archivo CSV o TXT</span>
                  <input
                    ref={fileInputRef}
                    id="autostock-csv-file"
                    type="file"
                    accept=".csv,.txt,.xlsx"
                    className="autostock-visually-hidden"
                    onChange={handleFileSelection}
                  />
                  <div
                    className={`autostock-dropzone${isDragging ? " is-dragging" : ""}`}
                    onDragOver={(event) => {
                      event.preventDefault();
                      setIsDragging(true);
                    }}
                    onDragLeave={() => setIsDragging(false)}
                    onDrop={handleFileDrop}
                  >
                    <svg
                      className="autostock-dropzone-icon"
                      viewBox="0 0 24 24"
                      fill="none"
                      aria-hidden="true"
                    >
                      <path
                        d="M12 16V4m0 0L7.5 8.5M12 4l4.5 4.5M5 14.5v3A2.5 2.5 0 0 0 7.5 20h9a2.5 2.5 0 0 0 2.5-2.5v-3"
                        stroke="currentColor"
                        strokeWidth="1.7"
                        strokeLinecap="round"
                        strokeLinejoin="round"
                      />
                    </svg>
                    <div className="autostock-dropzone-title">
                      Arrastra tu archivo CSV aquí o examina
                    </div>
                    <button
                      className="autostock-button autostock-button-secondary"
                      type="button"
                      onClick={() => fileInputRef.current?.click()}
                    >
                      Seleccionar archivo
                    </button>
                    <div className="autostock-file-meta" aria-live="polite">
                      {fileName || "CSV, TXT, XLSX · Hasta 20 MB"}
                    </div>
                  </div>
                </div>
              </div>
            </section>

            <section className="autostock-panel">
              <header className="autostock-panel-header">
                <div>
                  <h2>2. Filas de productos a sincronizar</h2>
                  <p>Ingresa o edita tus filas en formato SKU, precio, cantidad.</p>
                </div>
              </header>

              <div className="autostock-editor-shell">
                <div className="autostock-editor-toolbar">
                  <span className="autostock-format-pill">
                    Formato: SKU, precio, cantidad
                  </span>
                  <div className="autostock-inline-actions">
                    <button
                      className="autostock-button autostock-button-small"
                      type="button"
                      onClick={() => {
                        setCsvInput(SAMPLE_CSV);
                        setFileName("");
                        setPreviewSnapshot(null);
                        if (fileInputRef.current) fileInputRef.current.value = "";
                      }}
                    >
                      Cargar ejemplo
                    </button>
                    <button
                      className="autostock-button autostock-button-small"
                      type="button"
                      onClick={() => {
                        setCsvInput("");
                        setFileName("");
                        setPreviewSnapshot(null);
                        if (fileInputRef.current) fileInputRef.current.value = "";
                      }}
                    >
                      Limpiar
                    </button>
                  </div>
                </div>
                <div className="autostock-editor-row">
                  <div className="autostock-line-numbers" aria-hidden="true">
                    {csvInput.split(/\r?\n/).map((_, index) => (
                      <span key={index}>{index + 1}</span>
                    ))}
                  </div>
                  <textarea
                    id="autostock-csv-textarea"
                    className="autostock-control autostock-editor"
                    rows={6}
                    value={csvInput}
                    onChange={(event) => {
                      setCsvInput(event.target.value);
                      setFileName("");
                    }}
                    placeholder={"SKU-001, 56.90, 25\nSKU-002, 119.00, 10"}
                    aria-label="Filas de SKU, precio y cantidad"
                    spellCheck={false}
                  />
                </div>
              </div>

              <div className="autostock-editor-footer">
                <div className="autostock-inline-actions">
                  <button
                    className="autostock-button autostock-button-preview"
                    type="button"
                    onClick={() => runAction("preview")}
                    disabled={isSubmitting || !selectedLocationId}
                  >
                    {isSubmitting ? "Validando..." : "Previsualizar cambios"}
                  </button>
                  <button
                    className="autostock-button autostock-button-apply"
                    type="button"
                    onClick={() => runAction("sync")}
                    disabled={!canApply || isSubmitting}
                  >
                    {isSubmitting ? "Aplicando..." : "Aplicar cambios"}
                  </button>
                </div>
                <span className="autostock-row-counter" aria-live="polite">
                  {parsedRows.length}{" "}
                  {parsedRows.length === 1 ? "fila detectada" : "filas detectadas"}
                </span>
              </div>
              {!canApply && data?.mode === "preview" && !data.fatalError && (
                <div className="autostock-notice" role="status">
                  Los datos o la ubicación cambiaron. Genera una nueva vista
                  previa antes de aplicar.
                </div>
              )}
            </section>

            <section className="autostock-panel autostock-preview-panel">
              <header className="autostock-panel-header autostock-preview-header">
                <div>
                  <h2>Vista previa de cambios</h2>
                  <p>
                    {data?.mode === "sync"
                      ? `Resultado de sincronización en ${data.locationName}.`
                      : "Revisa las filas validadas antes de aplicar los cambios."}
                  </p>
                </div>
                {data && !data.fatalError && (
                  <div
                    className="autostock-filter-tabs"
                    role="tablist"
                    aria-label="Filtrar filas por estado"
                  >
                    {(
                      [
                        ["all", `Todos (${data.results.length})`],
                        ["ready", `Listos (${data.summary.matchedOrUpdated})`],
                        [
                          "issues",
                          `Con error (${data.summary.totalRows - data.summary.matchedOrUpdated})`,
                        ],
                      ] as const
                    ).map(([filter, label]) => (
                      <button
                        key={filter}
                        className={`autostock-filter-tab${statusFilter === filter ? " is-active" : ""}`}
                        type="button"
                        role="tab"
                        aria-selected={statusFilter === filter}
                        onClick={() => setStatusFilter(filter)}
                      >
                        {label}
                      </button>
                    ))}
                  </div>
                )}
              </header>

              {data?.fatalError ? (
                <div className="autostock-notice" role="alert">
                  {data.fatalError}
                </div>
              ) : (
                <div className="autostock-table-wrap">
                  <table className="autostock-table">
                    <thead>
                      <tr>
                        <th scope="col">Código</th>
                        <th scope="col">SKU</th>
                        <th scope="col">Nombre</th>
                        <th scope="col">Precio</th>
                        <th scope="col">Cantidad</th>
                        <th scope="col">Status</th>
                        <th scope="col">Descripción</th>
                      </tr>
                    </thead>
                    <tbody>
                      {filteredResults.length ? (
                        filteredResults.map((item) => (
                          <tr key={`${item.lineNumber}-${item.sku}`}>
                            <td className="autostock-line-number">
                              {String(item.lineNumber).padStart(2, "0")}
                            </td>
                            <td className="autostock-mono">{item.sku}</td>
                            <td>{item.productTitle ?? "—"}</td>
                            <td className="autostock-price-cell">
                              {item.newPrice !== null &&
                              item.newPrice !== undefined
                                ? (
                                  <>
                                    <span>
                                      {item.oldPrice
                                        ? formatPrice(item.oldPrice, currencyCode)
                                        : "—"}{" "}
                                      → {formatPrice(item.newPrice, currencyCode)}
                                    </span>
                                    {getPriceChangePercent(
                                      item.oldPrice,
                                      item.newPrice,
                                    ) && (
                                      <span
                                        className={`autostock-price-change${Number(item.newPrice) >= Number(item.oldPrice) ? " is-up" : " is-down"}`}
                                      >
                                        {getPriceChangePercent(
                                          item.oldPrice,
                                          item.newPrice,
                                        )}
                                      </span>
                                    )}
                                  </>
                                )
                                : item.oldPrice
                                  ? formatPrice(item.oldPrice, currencyCode)
                                  : "—"}
                            </td>
                            <td className="autostock-nowrap">
                              {item.newQuantity !== null &&
                              item.newQuantity !== undefined
                                ? `${item.newQuantity} un.`
                                : "—"}
                            </td>
                            <td>
                              <span
                                className={`autostock-status-badge is-${statusPresentation[item.status].tone}`}
                              >
                                {statusPresentation[item.status].label}
                              </span>
                            </td>
                            <td>{item.message}</td>
                          </tr>
                        ))
                      ) : (
                        <tr>
                          <td colSpan={7} className="autostock-empty-state">
                            {data
                              ? "No hay filas para este filtro."
                              : "Previsualiza los cambios para consultar los productos y su estado en Shopify."}
                          </td>
                        </tr>
                      )}
                    </tbody>
                  </table>
                </div>
              )}
            </section>
          </div>

          <aside className="autostock-sidebar">
            <section className="autostock-panel">
              <h2>Resumen del lote</h2>
              <div className="autostock-summary-grid">
                <div className="autostock-summary-card">
                  <span>Total filas</span>
                  <strong>{data?.summary.totalRows ?? parsedRows.length}</strong>
                </div>
                <div className="autostock-summary-card is-success">
                  <span>{data ? "Listas" : "Formato válido"}</span>
                  <strong>{readyCount}</strong>
                </div>
                <div className="autostock-summary-card is-critical">
                  <span>Omitidas</span>
                  <strong>{skippedCount}</strong>
                </div>
              </div>
              <div className="autostock-progress-label">
                <span>Progreso de validación</span>
                <strong>
                  {data
                    ? `${data.summary.totalRows === 0 ? 0 : Math.round((data.results.length / data.summary.totalRows) * 100)}%`
                    : "Pendiente"}
                </strong>
              </div>
              <div
                className="autostock-progress-track"
                role="progressbar"
                aria-valuenow={
                  data
                    ? data.summary.totalRows === 0
                      ? 0
                      : Math.round(
                          (data.results.length / data.summary.totalRows) * 100,
                        )
                    : 0
                }
                aria-valuemin={0}
                aria-valuemax={100}
                aria-label="Progreso de validación"
              >
                <span
                  style={{
                    width: `${
                      data && data.summary.totalRows > 0
                        ? Math.round(
                            (data.results.length / data.summary.totalRows) *
                              100,
                          )
                        : 0
                    }%`,
                  }}
                />
              </div>
              {data && !data.fatalError && (
                <p className="autostock-help">
                  Ubicación: {data.locationName}
                </p>
              )}
            </section>

            <section className="autostock-panel">
              <h2>Guía de formato CSV</h2>
              <p className="autostock-help">
                Usa una fila por producto. Los campos se separan por coma, punto
                y coma o tabulación.
              </p>
              <pre className="autostock-example">{CSV_EXAMPLE}</pre>
              <button
                className="autostock-button autostock-button-secondary autostock-button-full"
                type="button"
                onClick={() => void copyExample()}
              >
                Copiar ejemplo
              </button>
            </section>

            <section className="autostock-panel">
              <h2>Reglas de protección</h2>
              <ul className="autostock-protections">
                <li>
                  <strong>SKU duplicado</strong>
                  <span>Se omite para evitar actualizaciones ambiguas.</span>
                </li>
                <li>
                  <strong>Validación de formato</strong>
                  <span>Las filas inválidas no se aplican.</span>
                </li>
                <li>
                  <strong>Modo Dry-Run</strong>
                  <span>La vista previa no modifica productos ni inventario.</span>
                </li>
                <li>
                  <strong>Idempotencia</strong>
                  <span>La actualización de inventario usa una clave única.</span>
                </li>
              </ul>
            </section>
          </aside>
        </div>
      </div>
      </main>
    </div>
  );
}

export const headers: HeadersFunction = (headersArgs) => {
  return boundary.headers(headersArgs);
};