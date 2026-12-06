import { useEffect, useMemo, useRef, useState } from "react";
import L from "leaflet";
import "leaflet/dist/leaflet.css";
import * as XLSX from "xlsx";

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

type Coordinate = {
  lat: number;
  lng: number;
};

type FitCriteria = {
  mode: "plans" | "structure";
  width: number;
  depth: number;
};

const fitsDirectly = (lot: Lot, criteria: FitCriteria) =>
  criteria.mode === "structure"
    ? lot.buildableWidth >= criteria.width && lot.buildableDepth >= criteria.depth
    : lot.width >= criteria.width && lot.depth >= criteria.depth;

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
  coordinates,
  criteria,
  selectedParcel,
  compact = false,
  onSelect,
  onParcelSelect,
}: {
  lots: Lot[];
  coordinates: Record<string, Coordinate>;
  criteria: FitCriteria | null;
  selectedParcel?: string;
  compact?: boolean;
  onSelect?: () => void;
  onParcelSelect?: (parcelId: string) => void;
}) {
  const mapElement = useRef<HTMLDivElement>(null);
  const points = lots.flatMap((lot) => {
    const coordinate = coordinates[lot.parcelId];
    return coordinate ? [{ lot, coordinate }] : [];
  });

  useEffect(() => {
    if (!mapElement.current || !points.length) return;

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

    const bounds = L.latLngBounds([]);
    let selectedMarker: L.CircleMarker | undefined;
    points.forEach(({ lot, coordinate }) => {
      const directlyFits = Boolean(criteria && fitsDirectly(lot, criteria));
      const isSelected = !compact && lot.parcelId === selectedParcel;
      const marker = L.circleMarker([coordinate.lat, coordinate.lng], {
        radius: compact ? 7 : isSelected ? 13 : 9,
        color: "#111820",
        weight: isSelected ? 3 : 1,
        fillColor: directlyFits
          ? "#82c735"
          : criteria?.mode === "structure"
            ? "#efb45f"
            : "#ffd735",
        fillOpacity: 1,
      }).addTo(map);

      const popupLink = document.createElement("button");
      popupLink.type = "button";
      popupLink.className = "map-popup-link";
      popupLink.textContent = lot.address;
      popupLink.addEventListener("click", () => onParcelSelect?.(lot.parcelId));
      marker.bindPopup(popupLink);
      if (isSelected) selectedMarker = marker;
      bounds.extend([coordinate.lat, coordinate.lng]);
    });

    if (compact || points.length === 1) {
      map.setView([points[0].coordinate.lat, points[0].coordinate.lng], 18);
    } else {
      map.fitBounds(bounds, { padding: [35, 35], maxZoom: 16 });
    }
    selectedMarker?.openPopup();

    return () => {
      map.remove();
    };
  }, [compact, coordinates, criteria, onParcelSelect, points, selectedParcel]);

  if (!points.length) {
    return (
      <div className={`image-placeholder ${compact ? "parcel-map-compact" : ""}`}>
        <span>Locating parcel…</span>
        <small>Map location</small>
      </div>
    );
  }

  const map = (
    <div
      ref={mapElement}
      className={`parcel-map ${compact ? "parcel-map-compact" : ""}`}
      aria-label={compact ? `Map location for ${lots[0]?.address}` : "Map of filtered parcels"}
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
  const [coordinates, setCoordinates] = useState<Record<string, Coordinate>>({});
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
    if (!data?.lots.length) {
      setCoordinates({});
      return;
    }

    const controller = new AbortController();
    Promise.all(
      data.lots.map(async (lot) => {
        const query = encodeURIComponent(`${lot.address}, Detroit, MI`);
        const endpoint =
          `https://geocode.arcgis.com/arcgis/rest/services/World/GeocodeServer/` +
          `findAddressCandidates?SingleLine=${query}&f=json&outFields=Match_addr&maxLocations=1`;

        try {
          const response = await fetch(endpoint, { signal: controller.signal });
          if (!response.ok) return null;
          const result = (await response.json()) as {
            candidates?: Array<{ location?: { x: number; y: number } }>;
          };
          const location = result.candidates?.[0]?.location;
          return location ? ([lot.parcelId, { lat: location.y, lng: location.x }] as const) : null;
        } catch {
          return null;
        }
      }),
    ).then((entries) => {
      if (controller.signal.aborted) return;
      setCoordinates(
        Object.fromEntries(entries.filter((entry): entry is NonNullable<typeof entry> => !!entry)),
      );
    });

    return () => controller.abort();
  }, [data]);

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

  const compatibleLots = useMemo(() => {
    if (!data || !fitCriteria || fitCriteria.width <= 0 || fitCriteria.depth <= 0) return [];
    return data.lots.filter(
      (lot) =>
        (fitsDirectly(lot, fitCriteria) || needsAdjacentLot(lot, fitCriteria)) &&
        lot.address.toLowerCase().includes(query.trim().toLowerCase()),
    );
  }, [data, fitCriteria, query]);

  const displayedLots = useMemo(
    () =>
      [...compatibleLots].sort(
        (first, second) =>
          Number(Boolean(fitCriteria && fitsDirectly(second, fitCriteria))) -
          Number(Boolean(fitCriteria && fitsDirectly(first, fitCriteria))),
      ),
    [compatibleLots, fitCriteria],
  );
  const selectedLot =
    displayedLots.find((lot) => lot.parcelId === selectedParcel) ?? displayedLots[0];

  const categoryMetrics = useMemo(() => {
    const requiredArea =
      planningMode === "plans" && activePlan ? activePlan.width * activePlan.depth : 0;
    const calculateMetric = (label: string, lots: Lot[], subtitle: string) => {
      const buildableByRight = lots.filter(
        (lot) =>
          fitCriteria &&
          (planningMode === "structure"
            ? fitsDirectly(lot, fitCriteria)
            : requiredArea > 0 && lot.squareFootage >= requiredArea),
      ).length;
      const percentage = lots.length ? Math.round((buildableByRight / lots.length) * 100) : 0;
      return { label, subtitle, percentage };
    };

    const allLots = data?.lots ?? [];
    const vacantLots = allLots.filter((lot) =>
      lot.dlbaProperty.trim().toLowerCase().startsWith("y"),
    );
    const distributionMetrics = ["Large", "Average", "Small"].map((distribution) => {
      const lots = (data?.lots ?? []).filter(
        (lot) => lot.distribution.trim().toLowerCase() === distribution.toLowerCase(),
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
  }, [activePlan, data, fitCriteria, planningMode]);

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

          {isLoading ? (
            <div className="loading-state">Reading workbook…</div>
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
                            <dt>{planningMode === "structure" ? "Buildable size" : "Lot size"}</dt>
                            <dd>
                              {planningMode === "structure"
                                ? `${lot.buildableWidth} × ${lot.buildableDepth} ft`
                                : `${lot.width} × ${lot.depth} ft`}
                            </dd>
                          </div>
                        </dl>
                        <div className="lot-media">
                          <ParcelMap
                            lots={[lot]}
                            coordinates={coordinates}
                            criteria={fitCriteria}
                            selectedParcel={selectedParcel}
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
                lots={displayedLots}
                coordinates={coordinates}
                criteria={fitCriteria}
                selectedParcel={selectedParcel}
                onParcelSelect={(parcelId) => {
                  setSelectedParcel(parcelId);
                  setView("list");
                }}
              />
              <div className="map-legend" aria-label="Map marker legend">
                <div>
                  <span className="legend-dot legend-dot-green" />
                  Automatically acceptable
                </div>
                {planningMode === "plans" ? (
                  <div>
                    <span className="legend-dot legend-dot-yellow" />
                    Adjacent property may be available
                  </div>
                ) : (
                  <div>
                    <span className="legend-dot legend-dot-orange" />
                    Adjacent lot may accommodate the proposed structure
                  </div>
                )}
              </div>
            </div>
          )}
        </section>
      </div>
    </main>
  );
}
