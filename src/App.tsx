import { useEffect, useMemo, useRef, useState } from "react";
import L from "leaflet";
import "leaflet/dist/leaflet.css";
import * as XLSX from "xlsx";
import proj4 from "proj4";

const assets = "/assets";

type SheetRow = Record<string, string | number | boolean | undefined>;

type Lot = {
  parcelId: string;
  address: string;
  neighborhood: string;
  width: number;
  depth: number;
  buildableWidth: number;
  buildableDepth: number;
  squareFootage: number;
  zone: string;
  distribution: string;
  adjacentProperty: string;
  dlbaProperty: string;
  plotImage: string;
};

type GeoLot = Lot & {
  vacant: boolean;
  maxStructureRows: Array<{ width: number; depth: number }>;
};

type Plan = {
  name: string;
  category: string;
  image: string;
  width: number;
  depth: number;
};

type DashboardData = {
  lots: Lot[];
  plans: Plan[];
  lowThreshold: number;
  highThreshold: number;
};

type MapLayerName = "lotGeoms" | "buildableAreas" | "maxStructure" | "lotPoints";
type ParcelMapLayers = Record<MapLayerName, GeoJSON.Feature[]>;
type ParcelLayerIndex = Map<string, ParcelMapLayers>;

const mapLayerSources: Array<[MapLayerName, string]> = [
  ["lotGeoms", `${import.meta.env.BASE_URL}data/map-layers/lot-geoms.geojson`],
  ["buildableAreas", `${import.meta.env.BASE_URL}data/map-layers/buildable-area.geojson`],
  ["maxStructure", `${import.meta.env.BASE_URL}data/map-layers/max-structure.geojson`],
  ["lotPoints", `${import.meta.env.BASE_URL}data/map-layers/lot-points.geojson`],
];

proj4.defs(
  "EPSG:2253",
  "+proj=lcc +lat_0=41.5 +lon_0=-84.3666666666667 +lat_1=43.6666666666667 +lat_2=42.1 +x_0=3999999.999984 +y_0=0 +ellps=GRS80 +towgs84=0,0,0,0,0,0,0 +units=ft +no_defs",
);

const normalizeParcelId = (parcelId: unknown) =>
  String(parcelId ?? "").trim().replace(/\.0+$/, "").replace(/\.$/, "");

const hasCompatibleDimensions = (lot: GeoLot, criteria: FitCriteria) =>
  lot.maxStructureRows.some(
    (row) => {
      const width = criteria.mode === "plans" ? lot.width : row.width;
      const depth = criteria.mode === "plans" ? lot.depth : row.depth;
      return width >= criteria.width && depth >= criteria.depth;
    },
  );

const reprojectCoordinates = (coordinates: unknown): unknown => {
  if (!Array.isArray(coordinates)) return coordinates;
  if (typeof coordinates[0] === "number" && typeof coordinates[1] === "number") {
    const [longitude, latitude] = proj4("EPSG:2253", "EPSG:4326", [
      coordinates[0],
      coordinates[1],
    ]);
    return [longitude, latitude, ...coordinates.slice(2)];
  }
  return coordinates.map(reprojectCoordinates);
};

const reprojectGeometry = (geometry: GeoJSON.Geometry): GeoJSON.Geometry => {
  if (geometry.type === "GeometryCollection") {
    return { ...geometry, geometries: geometry.geometries.map(reprojectGeometry) };
  }
  return {
    ...geometry,
    coordinates: reprojectCoordinates(geometry.coordinates),
  } as GeoJSON.Geometry;
};

async function loadParcelLayerIndex(signal: AbortSignal): Promise<ParcelLayerIndex> {
  const parcelIndex: ParcelLayerIndex = new Map();

  for (const [layerName, url] of mapLayerSources) {
    const response = await fetch(url, { signal });
    if (!response.ok) throw new Error(`The ${layerName} GeoJSON layer could not be loaded.`);
    const collection = (await response.json()) as GeoJSON.FeatureCollection;

    for (const feature of collection.features) {
      if (feature.geometry) feature.geometry = reprojectGeometry(feature.geometry);
      const parcelId = normalizeParcelId(feature.properties?.parcel_id);
      if (!parcelId) continue;

      let parcelLayers = parcelIndex.get(parcelId);
      if (!parcelLayers) {
        parcelLayers = { lotGeoms: [], buildableAreas: [], maxStructure: [], lotPoints: [] };
        parcelIndex.set(parcelId, parcelLayers);
      }
      parcelLayers[layerName].push(feature);
    }
  }

  return parcelIndex;
}

type FitCriteria = {
  mode: "plans" | "structure";
  width: number;
  depth: number;
};

const fitsDirectly = (lot: Lot, criteria: FitCriteria) =>
  lot.buildableWidth >= criteria.width && lot.buildableDepth >= criteria.depth;

const needsAdjacentLot = (lot: Lot, criteria: FitCriteria) =>
  (criteria.mode === "structure"
    ? lot.buildableDepth >= criteria.depth && lot.buildableWidth < criteria.width
    : lot.depth >= criteria.depth && lot.width < criteria.width) &&
  lot.adjacentProperty.trim().toLowerCase().startsWith("y");

const defaultPlanDetails = [
  {
    name: "The Macey",
    category: "Single-Family Residential",
    image: `${assets}/01349.png`,
    width: 30,
    depth: 100,
  },
  {
    name: "The Laney",
    category: "Single-Family Residential",
    image: `${assets}/5de3a.png`,
    width: 40,
    depth: 115,
  },
  {
    name: "The Duke",
    category: "Single-Family Residential",
    image: `${assets}/974e6.png`,
    width: 50,
    depth: 125,
  },
];

const value = (row: SheetRow, ...keys: string[]) => {
  for (const key of keys) {
    if (row[key] !== undefined && row[key] !== "") return row[key];
  }
  return "";
};

const numberValue = (input: unknown) => {
  const parsed = Number(input);
  return Number.isFinite(parsed) ? parsed : 0;
};

const imageValue = (row: SheetRow, ...keys: string[]) => String(value(row, ...keys)).trim();

function parseWorkbook(buffer: ArrayBuffer): DashboardData {
  const workbook = XLSX.read(buffer, { type: "array" });
  const getRows = (name: string) => {
    const sheet = workbook.Sheets[name];
    return sheet ? XLSX.utils.sheet_to_json<SheetRow>(sheet, { defval: "" }) : [];
  };

  // Only the three active sheets are read; every sheet prefixed "Old" is ignored.
  const plotRows = getRows("Sample Plots");
  const distributionRows = getRows("LotDistribution");
  const layoutRows = getRows("Pre-Approved Layouts");
  const plotSheet = workbook.Sheets["Sample Plots"];
  const layoutSheet = workbook.Sheets["Pre-Approved Layouts"];

  const imageFromCell = (sheet: XLSX.WorkSheet | undefined, address: string, fallback: string) => {
    const cell = sheet?.[address] as (XLSX.CellObject & { l?: { Target?: string } }) | undefined;
    return String(cell?.l?.Target || fallback).trim();
  };

  if (!plotRows.length) {
    throw new Error('The workbook needs a "Sample Plots" sheet with at least one lot.');
  }

  const lots = plotRows
    .map((row, index) => ({
      parcelId: String(value(row, "Parcel ID", "ParcelID")),
      address: String(value(row, "Address", "Street Address")),
      neighborhood: String(value(row, "Neighborhood")),
      width: numberValue(value(row, "Width of Plot", "Width")),
      depth: numberValue(value(row, "Depth of Plot", "Depth")),
      buildableWidth: numberValue(value(row, "Buildable Width")),
      buildableDepth: numberValue(value(row, "Buildable Depth")),
      squareFootage: numberValue(value(row, "Square Footage", "Area")),
      zone: String(value(row, "Zone", "Zoning")),
      distribution: String(value(row, "Lot Distribution", "Distribution")),
      adjacentProperty: String(value(row, "Adjacent Property")),
      dlbaProperty: String(value(row, "DLBA Property (y/n)", "DLBA Property")),
      plotImage: imageFromCell(
        plotSheet,
        `D${index + 2}`,
        imageValue(row, "Image of Plot", "Plot Image", "Property Image"),
      ),
    }))
    .filter((lot) => lot.address && lot.parcelId);

  const threshold = distributionRows[0] ?? {};
  const lowThreshold = numberValue(value(threshold, "Average low-end", "Low", "Minimum")) || 3500;
  const highThreshold =
    numberValue(value(threshold, "Average high-end", "High", "Maximum")) || 5000;

  const plans = layoutRows
    .map((row, index) => {
      const name = String(value(row, "Name", "Plan")).trim();
      const knownPlan = defaultPlanDetails.find(
        (plan) => plan.name.toLowerCase() === name.toLowerCase(),
      );

      return {
        name,
        category: String(
          value(row, "Category", "Use") || knownPlan?.category || "Permit-Ready Plan",
        ),
        image: imageFromCell(layoutSheet, `A${index + 2}`, imageValue(row, "Image", "Plan Image")),
        width: numberValue(value(row, "Plot Width", "Width")),
        depth: numberValue(value(row, "Plot Depth", "Depth")),
      };
    })
    .filter((plan) => plan.name && plan.width > 0 && plan.depth > 0);

  return {
    lots,
    plans: plans.length ? plans : defaultPlanDetails,
    lowThreshold,
    highThreshold,
  };
}

const formatArea = (area: number) =>
  new Intl.NumberFormat("en-US", { maximumFractionDigits: 0 }).format(area);

function PropertyImage({ src, label }: { src: string; label: string }) {
  const [failed, setFailed] = useState(false);

  useEffect(() => {
    setFailed(false);
  }, [src]);

  if (!src || failed) {
    return (
      <div className="image-placeholder" role="img" aria-label={`${label}: no image input`}>
        <span>No image input</span>
        <small>{label}</small>
      </div>
    );
  }

  return <img src={src} alt={label} onError={() => setFailed(true)} />;
}

function ParcelMap({
  lots,
  layers,
  layersError,
  compact = false,
  onSelect,
  onParcelSelect,
}: {
  lots: Array<Pick<Lot, "parcelId" | "address">>;
  layers: ParcelLayerIndex | null;
  layersError: string;
  compact?: boolean;
  onSelect?: () => void;
  onParcelSelect?: (parcelId: string) => void;
}) {
  const mapElement = useRef<HTMLDivElement>(null);
  const parcelLayers = useMemo(() => {
    const result: ParcelMapLayers = {
      lotGeoms: [],
      buildableAreas: [],
      maxStructure: [],
      lotPoints: [],
    };
    const seen = new Set<string>();

    lots.forEach((lot) => {
      const parcelId = normalizeParcelId(lot.parcelId);
      if (seen.has(parcelId)) return;
      seen.add(parcelId);
      const features = layers?.get(parcelId);
      if (!features) return;
      result.lotGeoms.push(...features.lotGeoms);
      result.buildableAreas.push(...features.buildableAreas);
      result.maxStructure.push(...features.maxStructure);
      result.lotPoints.push(...features.lotPoints);
    });

    return result;
  }, [layers, lots]);
  const featureCount = Object.values(parcelLayers).reduce(
    (count, features) => count + features.length,
    0,
  );

  useEffect(() => {
    if (!mapElement.current || !featureCount) return;

    const map = L.map(mapElement.current, {
      attributionControl: !compact,
      zoomControl: !compact,
      preferCanvas: true,
    });
    L.tileLayer(
      "https://server.arcgisonline.com/ArcGIS/rest/services/World_Street_Map/MapServer/tile/{z}/{y}/{x}",
      {
        attribution: "Tiles &copy; Esri",
        maxZoom: 19,
      },
    ).addTo(map);
    const panes = [
      ["lotGeomsPane", 400],
      ["buildableAreasPane", 410],
      ["maxStructurePane", 420],
      ["lotPointsPane", 430],
    ] as const;
    panes.forEach(([name, zIndex]) => {
      map.createPane(name);
      map.getPane(name)!.style.zIndex = String(zIndex);
    });

    const lotByParcelId = new Map(
      lots.map((lot) => [normalizeParcelId(lot.parcelId), lot] as const),
    );
    const onEachFeature = (feature: GeoJSON.Feature, layer: L.Layer) => {
      const lot = lotByParcelId.get(normalizeParcelId(feature.properties?.parcel_id));
      if (!lot) return;

      if (onParcelSelect) {
        const popupLink = document.createElement("button");
        popupLink.type = "button";
        popupLink.className = "map-popup-link";
        popupLink.textContent = lot.address;
        popupLink.addEventListener("click", () => onParcelSelect(lot.parcelId));
        layer.bindPopup(popupLink);
      } else {
        const popupLabel = document.createElement("div");
        popupLabel.textContent = `${lot.address} · Parcel ${lot.parcelId}`;
        layer.bindPopup(popupLabel);
      }
    };
    const bounds = L.latLngBounds([]);
    const addGeoJsonLayer = (layer: L.GeoJSON) => {
      layer.addTo(map);
      const layerBounds = layer.getBounds();
      if (layerBounds.isValid()) bounds.extend(layerBounds);
    };
    const toFeatureCollection = (features: GeoJSON.Feature[]): GeoJSON.FeatureCollection => ({
      type: "FeatureCollection",
      features,
    });

    addGeoJsonLayer(
      L.geoJSON(
        toFeatureCollection(parcelLayers.lotGeoms),
        {
          pane: "lotGeomsPane",
          style: {
            color: "#542080",
            weight: compact ? 1 : 1.5,
            fillColor: "#9b59d0",
            fillOpacity: 0.38,
          },
          onEachFeature,
        },
      ),
    );
    addGeoJsonLayer(
      L.geoJSON(
        toFeatureCollection(parcelLayers.buildableAreas),
        {
          pane: "buildableAreasPane",
          style: { color: "#a84f10", weight: 1, fillColor: "#f28c28", fillOpacity: 0.58 },
          onEachFeature,
        },
      ),
    );
    addGeoJsonLayer(
      L.geoJSON(
        toFeatureCollection(parcelLayers.maxStructure),
        {
          pane: "maxStructurePane",
          style: { color: "#176b87", weight: 1, fillColor: "#4bb5c7", fillOpacity: 0.35 },
          onEachFeature,
        },
      ),
    );
    addGeoJsonLayer(
      L.geoJSON(
        toFeatureCollection(parcelLayers.lotPoints),
        {
          onEachFeature,
          pointToLayer: (_feature, latlng) =>
            L.circleMarker(latlng, {
              pane: "lotPointsPane",
              radius: compact ? 3 : 4,
              color: "#7f1010",
              weight: 1,
              fillColor: "#e32636",
              fillOpacity: 1,
            }),
        },
      ),
    );

    if (bounds.isValid()) {
      map.fitBounds(bounds, {
        padding: compact ? [5, 5] : [35, 35],
        maxZoom: compact ? 19 : 17,
      });
    }

    return () => {
      map.remove();
    };
  }, [compact, featureCount, onParcelSelect, parcelLayers, lots]);

  if (!layers || !featureCount) {
    return (
      <div className={`image-placeholder ${compact ? "parcel-map-compact" : ""}`}>
        <span>{layersError || (layers ? "No parcel geometry available" : "Loading map layers…")}</span>
        <small>{compact ? lots[0]?.address : "Parcel geometry"}</small>
      </div>
    );
  }

  const map = (
    <div
      ref={mapElement}
      className={`parcel-map ${compact ? "parcel-map-compact" : ""}`}
      aria-label={compact ? `Parcel geometry for ${lots[0]?.address}` : "Parcel and buildable area GeoJSON map"}
    />
  );

  if (!compact) return map;

  return (
    <div className="parcel-map-shell">
      {map}
      <button
        type="button"
        className="compact-map-link"
        onClick={(event) => {
          event.stopPropagation();
          onSelect?.();
        }}
        aria-label={`Open ${lots[0]?.address} in Map View`}
      />
    </div>
  );
}

export default function App() {
  const [data, setData] = useState<DashboardData | null>(null);
  const [error, setError] = useState("");
  const [selectedPlan, setSelectedPlan] = useState(1);
  const [planningMode, setPlanningMode] = useState<"plans" | "structure">("plans");
  const [structureWidth, setStructureWidth] = useState(24);
  const [structureDepth, setStructureDepth] = useState(50);
  const [selectedParcel, setSelectedParcel] = useState("");
  const [query, setQuery] = useState("");
  const [view, setView] = useState<"list" | "map">("list");
  const [isLoading, setIsLoading] = useState(true);
  const [mapLayers, setMapLayers] = useState<ParcelLayerIndex | null>(null);
  const [mapLayersError, setMapLayersError] = useState("");
  const lotList = useRef<HTMLDivElement>(null);

  const loadBuffer = async (buffer: ArrayBuffer) => {
    setIsLoading(true);
    setError("");
    try {
      const nextData = parseWorkbook(buffer);
      setData(nextData);
      setSelectedPlan(nextData.plans.length > 1 ? 1 : 0);
      setSelectedParcel("");
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : "The workbook could not be read.");
    } finally {
      setIsLoading(false);
    }
  };

  const refreshWorkbook = () => {
    // fetch(`/data/plot-logic-sample.xlsx?refresh=${Date.now()}`, { cache: "no-store" })
    fetch(
      `${import.meta.env.BASE_URL}data/plot-logic-sample.xlsx?refresh=${Date.now()}`,
      { cache: "no-store" }
    )
      .then((response) => {
        if (!response.ok) throw new Error("The workbook could not be loaded.");
        return response.arrayBuffer();
      })
      .then((buffer) => loadBuffer(buffer))
      .catch((caught) => {
        setError(caught instanceof Error ? caught.message : "The workbook could not be loaded.");
        setIsLoading(false);
      });
  };

  useEffect(() => {
    refreshWorkbook();
  }, []);

  useEffect(() => {
    const controller = new AbortController();
    loadParcelLayerIndex(controller.signal)
      .then((layers) => setMapLayers(layers))
      .catch((caught) => {
        if (controller.signal.aborted) return;
        setMapLayersError(
          caught instanceof Error ? caught.message : "The parcel map layers could not be loaded.",
        );
      });

    return () => controller.abort();
  }, []);

  useEffect(() => {
    if (view !== "list" || !selectedParcel) return;
    const row = lotList.current?.querySelector(`[data-parcel-id="${CSS.escape(selectedParcel)}"]`);
    row?.scrollIntoView({ block: "nearest" });
  }, [selectedParcel, view]);

  const activePlan = data?.plans[selectedPlan];
  const fitCriteria = useMemo<FitCriteria | null>(
    () =>
      planningMode === "structure"
        ? { mode: "structure", width: structureWidth, depth: structureDepth }
        : activePlan
          ? { mode: "plans", width: activePlan.width, depth: activePlan.depth }
          : null,
    [activePlan, planningMode, structureDepth, structureWidth],
  );

  const geoLots = useMemo<GeoLot[]>(() => {
    if (!mapLayers) return [];

    return [...mapLayers.entries()].flatMap(([parcelId, layers]) => {
      const point = layers.lotPoints[0]?.properties;
      if (!point) return [];

      const maxStructureRows = layers.maxStructure.flatMap((feature) => {
        const width = Number(feature.properties?.buildable_width_ft);
        const depth = Number(feature.properties?.buildable_depth_ft);
        return Number.isFinite(width) && Number.isFinite(depth) ? [{ width, depth }] : [];
      });
      const bestStructure = [...maxStructureRows].sort(
        (first, second) => second.width * second.depth - first.width * first.depth,
      )[0];
      const lotArea = Number(point.lot_area_sqft) || 0;
      const lowThreshold = data?.lowThreshold ?? 3500;
      const highThreshold = data?.highThreshold ?? 5000;
      const distribution =
        lotArea > highThreshold ? "Large" : lotArea < lowThreshold ? "Small" : "Average";
      const vacantValue = String(point.vacant ?? "").trim().toLowerCase();

      return [{
        parcelId,
        address: String(point.dlba_address || `Parcel ${parcelId}`),
        neighborhood: String(point.dlba_neighborhood || ""),
        width: Number(point.lot_width) || 0,
        depth: Number(point.lot_depth) || 0,
        buildableWidth: bestStructure?.width ?? 0,
        buildableDepth: bestStructure?.depth ?? 0,
        squareFootage: lotArea,
        zone: String(point.zone || point.zone_prop || ""),
        distribution,
        adjacentProperty: "",
        dlbaProperty: "",
        plotImage: "",
        vacant: ["true", "yes", "y", "1"].includes(vacantValue),
        maxStructureRows,
      }];
    });
  }, [data?.highThreshold, data?.lowThreshold, mapLayers]);

  const compatibleLots = useMemo(() => {
    if (!fitCriteria || fitCriteria.width <= 0 || fitCriteria.depth <= 0) return [];
    const search = query.trim().toLowerCase();

    return geoLots
      .filter(
        (lot) =>
          hasCompatibleDimensions(lot, fitCriteria) &&
          lot.address.toLowerCase().includes(search),
      )
      .map((lot) => {
        const fittingStructure =
          fitCriteria.mode === "structure"
            ? lot.maxStructureRows.find(
                ({ width, depth }) => width >= fitCriteria.width && depth >= fitCriteria.depth,
              )
            : undefined;
        return fittingStructure
          ? {
              ...lot,
              buildableWidth: fittingStructure.width,
              buildableDepth: fittingStructure.depth,
            }
          : lot;
      });
  }, [fitCriteria, geoLots, query]);

  const displayedLots = useMemo(() => compatibleLots, [compatibleLots]);
  const mapLots = useMemo(
    () => displayedLots.map(({ parcelId, address }) => ({ parcelId, address })),
    [displayedLots],
  );
  const selectedLot =
    displayedLots.find((lot) => lot.parcelId === selectedParcel) ?? displayedLots[0];

  const categoryMetrics = useMemo(() => {
    const calculateMetric = (label: string, lots: GeoLot[], subtitle: string) => {
      const buildableByRight = lots.filter(
        (lot) => fitCriteria && hasCompatibleDimensions(lot, fitCriteria),
      ).length;
      const percentage = lots.length ? Math.round((buildableByRight / lots.length) * 100) : 0;
      return { label, subtitle, percentage };
    };

    const vacantLots = geoLots.filter((lot) => lot.vacant);
    const distributionMetrics = ["Large", "Average", "Small"].map((distribution) => {
      const lots = geoLots.filter(
        (lot) => lot.distribution.toLowerCase() === distribution.toLowerCase(),
      );
      const subtitle =
        distribution === "Large"
          ? `> ${formatArea(data?.highThreshold ?? 5000)} ft²`
          : distribution === "Small"
            ? `< ${formatArea(data?.lowThreshold ?? 3500)} ft²`
            : `${formatArea(data?.lowThreshold ?? 3500)}–${formatArea(
                data?.highThreshold ?? 5000,
              )} ft²`;
      return calculateMetric(`${distribution} Lots`, lots, subtitle);
    });

    return [calculateMetric("All Vacant Lots", vacantLots, ""), ...distributionMetrics];
  }, [data?.highThreshold, data?.lowThreshold, fitCriteria, geoLots]);

  const flags = useMemo(() => {
    if (!fitCriteria) return [];
    if (planningMode === "structure") {
      const orangeMeaning = "Adjacent lot is available that may accommodate the proposed structure";
      if (!selectedLot) return [orangeMeaning];
      if (fitsDirectly(selectedLot, fitCriteria)) {
        return ["Structure fits within buildable dimensions", orangeMeaning];
      }
      if (needsAdjacentLot(selectedLot, fitCriteria)) {
        return [orangeMeaning];
      }
    }

    if (!selectedLot) return [];
    const messages: string[] = [];
    const availableWidth =
      planningMode === "structure" ? selectedLot.buildableWidth : selectedLot.width;
    const availableDepth =
      planningMode === "structure" ? selectedLot.buildableDepth : selectedLot.depth;
    if (availableWidth < fitCriteria.width)
      messages.push(`Needs ${fitCriteria.width - availableWidth} ft more width`);
    if (availableDepth < fitCriteria.depth)
      messages.push(`Needs ${fitCriteria.depth - availableDepth} ft more depth`);
    if (!messages.length) messages.push("Plan fits within lot dimensions");
    if (planningMode === "plans" && selectedLot.adjacentProperty.toLowerCase().startsWith("y"))
      messages.push("Adjacent property may be available");
    return messages;
  }, [fitCriteria, planningMode, selectedLot]);

  const handlePlanSelection = (index: number) => {
    setSelectedPlan(index);
    setSelectedParcel("");
  };

  const handlePlanningMode = (mode: "plans" | "structure") => {
    setPlanningMode(mode);
    setSelectedParcel("");
  };

  return (
    <main className="app-shell">
      <header className="site-header">
        <div>
          <h1>Plot Logic</h1>
          <p>Project to Site Compatibility Tool</p>
        </div>
        <div className="header-actions">
          <img
            className="authority-logo"
            src={`${assets}/f1e2c.png`}
            alt="Detroit Land Bank Authority"
          />
        </div>
      </header>

      <div className="dashboard">
        {error && (
          <div className="error-banner" role="alert">
            <strong>Workbook error</strong>
            <span>{error}</span>
          </div>
        )}

        <section className="overview-grid" aria-label="Plan compatibility overview">
          <div className="panel plans-panel">
            <div className="section-heading">
              <h2 className="visually-hidden">Planning criteria</h2>
              <div className="planning-mode-toggle" aria-label="Planning criteria">
                <button
                  type="button"
                  className={planningMode === "plans" ? "active" : ""}
                  onClick={() => handlePlanningMode("plans")}
                >
                  Permit Ready Plans
                </button>
                <button
                  type="button"
                  className={planningMode === "structure" ? "active" : ""}
                  onClick={() => handlePlanningMode("structure")}
                >
                  Structure Dimensions
                </button>
              </div>
            </div>
            {planningMode === "plans" ? (
              <div className="plan-grid">
                {(data?.plans ?? defaultPlanDetails).map((plan, index) => (
                  <button
                    className={`plan-card ${selectedPlan === index ? "is-selected" : ""}`}
                    key={plan.name}
                    type="button"
                    onClick={() => handlePlanSelection(index)}
                    aria-pressed={selectedPlan === index}
                  >
                    <PropertyImage src={plan.image} label={plan.name} />
                    <span className="plan-copy">
                      <strong>{plan.name}</strong>
                      <small>{plan.category}</small>
                      {"width" in plan && plan.width > 0 && (
                        <em>
                          {plan.width} × {plan.depth} ft lot
                        </em>
                      )}
                    </span>
                  </button>
                ))}
              </div>
            ) : (
              <div className="structure-dimensions">
                <div className="structure-copy">
                  <span>Proposed structure</span>
                  <strong>
                    {structureWidth || 0} × {structureDepth || 0} ft
                  </strong>
                </div>
                <div className="dimension-inputs">
                  <label>
                    <span>Structure width</span>
                    <div>
                      <input
                        type="number"
                        min="1"
                        step="1"
                        value={structureWidth}
                        onChange={(event) =>
                          setStructureWidth(Math.max(0, Number(event.target.value)))
                        }
                      />
                      <small>ft</small>
                    </div>
                    <input
                      className="dimension-slider"
                      type="range"
                      min="1"
                      max="100"
                      step="1"
                      value={structureWidth}
                      onChange={(event) => setStructureWidth(Number(event.target.value))}
                      aria-label="Structure width slider"
                    />
                  </label>
                  <span className="dimension-by" aria-hidden="true">
                    ×
                  </span>
                  <label>
                    <span>Structure depth</span>
                    <div>
                      <input
                        type="number"
                        min="1"
                        step="1"
                        value={structureDepth}
                        onChange={(event) =>
                          setStructureDepth(Math.max(0, Number(event.target.value)))
                        }
                      />
                      <small>ft</small>
                    </div>
                    <input
                      className="dimension-slider"
                      type="range"
                      min="1"
                      max="200"
                      step="1"
                      value={structureDepth}
                      onChange={(event) => setStructureDepth(Number(event.target.value))}
                      aria-label="Structure depth slider"
                    />
                  </label>
                </div>
              </div>
            )}
          </div>

          <aside className="panel flags-panel">
            <div className="section-heading">
              <h2>Flags</h2>
            </div>
            <div className="flag-list">
              {flags.map((flag, index) => (
                <div
                  className={
                    planningMode === "structure" && flag.startsWith("Adjacent lot is available")
                      ? "flag-orange"
                      : index === 0 &&
                          selectedLot &&
                          fitCriteria &&
                          fitsDirectly(selectedLot, fitCriteria)
                        ? "flag-success"
                        : "flag-note"
                  }
                  key={flag}
                >
                  <span aria-hidden="true" />
                  <p>{flag}</p>
                </div>
              ))}
              {!selectedLot && <p className="empty-copy">Select a lot to review its fit.</p>}
            </div>
          </aside>

          <aside className="panel metrics-panel">
            <div className="section-heading">
              <h2>Category Metrics</h2>
            </div>
            <div className="metric-list">
              {categoryMetrics.map((metric) => (
                <div
                  className={`metric ${
                    metric.percentage <= 39
                      ? "metric-red"
                      : metric.percentage <= 70
                        ? "metric-orange"
                        : "metric-green"
                  }`}
                  key={metric.label}
                >
                  <strong>{metric.percentage}%</strong>
                  <span>
                    {metric.label}
                    {metric.subtitle && <small>{metric.subtitle}</small>}
                  </span>
                </div>
              ))}
            </div>
          </aside>
        </section>

        <section className="lots-panel">
          <div className="lots-toolbar">
            <div className="lots-title">
              <h2>Compatible Lots</h2>
              <span>{displayedLots.length} matches</span>
            </div>
            <div className="view-toggle" aria-label="Lot view">
              <button
                type="button"
                className={view === "list" ? "active" : ""}
                onClick={() => setView("list")}
              >
                List View
              </button>
              <button
                type="button"
                className={view === "map" ? "active" : ""}
                onClick={() => setView("map")}
              >
                Map View
              </button>
            </div>
            <label className="search-field">
              <img src={`${assets}/07111.svg`} alt="" />
              <span className="visually-hidden">Search addresses</span>
              <input
                value={query}
                onChange={(event) => setQuery(event.target.value)}
                placeholder="Search an address for compatibility"
              />
            </label>
          </div>

          {isLoading || (!mapLayers && !mapLayersError) ? (
            <div className="loading-state">
              {isLoading ? "Reading workbook…" : "Loading parcel data…"}
            </div>
          ) : view === "list" ? (
            <div className="lot-list" ref={lotList}>
              {displayedLots.map((lot) => {
                const isExpanded = selectedParcel === lot.parcelId;
                const directlyFits = Boolean(fitCriteria && fitsDirectly(lot, fitCriteria));
                const requiresAdjacentLot = Boolean(
                  fitCriteria && needsAdjacentLot(lot, fitCriteria),
                );

                return (
                  <div
                    className={`lot-row ${isExpanded ? "is-expanded" : ""}`}
                    key={lot.parcelId}
                    onClick={() => setSelectedParcel(isExpanded ? "" : lot.parcelId)}
                    onKeyDown={(event) => {
                      if (event.currentTarget !== event.target) return;
                      if (event.key === "Enter" || event.key === " ") {
                        event.preventDefault();
                        setSelectedParcel(isExpanded ? "" : lot.parcelId);
                      }
                    }}
                    role="button"
                    tabIndex={0}
                    aria-expanded={isExpanded}
                    data-parcel-id={lot.parcelId}
                  >
                    <div className="lot-identity">
                      {!isExpanded && directlyFits && (
                        <span
                          className="lot-dot lot-dot-green"
                          title="Fits without an adjacent lot"
                          aria-label="Fits without an adjacent lot"
                        />
                      )}
                      {!isExpanded && requiresAdjacentLot && (
                        <span
                          className={`lot-dot ${
                            planningMode === "structure" ? "lot-dot-orange" : ""
                          }`}
                          title={
                            planningMode === "structure"
                              ? "Adjacent lot may accommodate the proposed structure"
                              : "Adjacent lot needed for additional width"
                          }
                          aria-label={
                            planningMode === "structure"
                              ? "Adjacent lot may accommodate the proposed structure"
                              : "Adjacent lot needed for additional width"
                          }
                        />
                      )}
                      <div>
                        <strong>{lot.address}</strong>
                        <span className="compact-summary">
                          {lot.parcelId} - {formatArea(lot.squareFootage)} ft² - {lot.zone || "—"}
                        </span>
                        {isExpanded && (
                          <span className="neighborhood">{lot.neighborhood || "Detroit"}</span>
                        )}
                      </div>
                    </div>
                    {isExpanded && (
                      <>
                        <dl className="lot-details">
                          <div>
                            <dt>Parcel ID</dt>
                            <dd>{lot.parcelId}</dd>
                          </div>
                          <div>
                            <dt>Area</dt>
                            <dd>{formatArea(lot.squareFootage)} ft²</dd>
                          </div>
                          <div>
                            <dt>Zone</dt>
                            <dd>{lot.zone || "—"}</dd>
                          </div>
                          <div>
                            <dt>Buildable size</dt>
                            <dd>{lot.buildableWidth} × {lot.buildableDepth} ft</dd>
                          </div>
                        </dl>
                        <div className="lot-media">
                          <ParcelMap
                            lots={[lot]}
                            layers={mapLayers}
                            layersError={mapLayersError}
                            compact
                            onSelect={() => {
                              setSelectedParcel(lot.parcelId);
                              setView("map");
                            }}
                          />
                          <PropertyImage src={lot.plotImage} label="Image of plot" />
                        </div>
                      </>
                    )}
                    <span className="row-arrow" aria-hidden="true">
                      ›
                    </span>
                  </div>
                );
              })}
              {!displayedLots.length && (
                <div className="empty-state">
                  <strong>No compatible lots found</strong>
                  <p>
                    {planningMode === "structure"
                      ? "Try a different address or reduce the proposed structure dimensions."
                      : "Try a different address or choose another permit-ready plan."}
                  </p>
                </div>
              )}
            </div>
          ) : (
            <div className="map-view">
              <ParcelMap
                lots={mapLots}
                layers={mapLayers}
                layersError={mapLayersError}
              />
              <div className="map-legend" aria-label="Map layer legend">
                <div><span className="legend-swatch legend-swatch-lots" />LotGeom</div>
                <div><span className="legend-swatch legend-swatch-buildable" />Buildable area</div>
                <div><span className="legend-swatch legend-swatch-structure" />MaxStructure</div>
                <div><span className="legend-swatch legend-swatch-points" />Centroids</div>
              </div>
            </div>
          )}
        </section>
      </div>
    </main>
  );
}
