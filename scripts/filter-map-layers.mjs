import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";

const layerDirectory = resolve("OZFS/IndividualLayers");
const outputDirectory = resolve("public/data/map-layers");
const sourceNames = ["LotGeoms", "BuildableArea", "MaxStructure", "LotPoints"];

const normalizeParcelId = (value) =>
  String(value ?? "").trim().replace(/\.0+$/, "").replace(/\.$/, "");

const sample = JSON.parse(readFileSync(resolve(layerDirectory, "SubSample.geojson"), "utf8"));
const parcelIds = new Set(
  sample.features
    .map((feature) => normalizeParcelId(feature.properties?.parcel_id))
    .filter(Boolean),
);

if (parcelIds.size === 0) {
  throw new Error("SubSample.geojson did not contain any parcel_id values.");
}

mkdirSync(outputDirectory, { recursive: true });

for (const sourceName of sourceNames) {
  const source = JSON.parse(
    readFileSync(resolve(layerDirectory, `${sourceName}.geojson`), "utf8"),
  );
  const features = source.features.filter((feature) =>
    parcelIds.has(normalizeParcelId(feature.properties?.parcel_id)),
  ).map((feature) => ({
    ...feature,
    properties: {
      parcel_id: feature.properties?.parcel_id,
      ...(sourceName === "MaxStructure"
        ? {
            buildable_width_ft: feature.properties?.buildable_width_ft,
            buildable_depth_ft: feature.properties?.buildable_depth_ft,
          }
        : {}),
      ...(sourceName === "LotPoints"
        ? {
            dlba_address: feature.properties.dlba_address,
            dlba_neighborhood: feature.properties?.dlba_neighborhood,
            lot_area_sqft: feature.properties?.lot_area_sqft,
            lot_area: feature.properties?.lot_area,
            lot_width: feature.properties?.lot_width,
            lot_depth: feature.properties?.lot_depth,
            zone: feature.properties?.zone,
            vacant: feature.properties?.vacant,
          }
        : {}),
    },
  }));
  const filtered = { ...source, features };
  const outputName = `${sourceName.replace(/([a-z])([A-Z])/g, "$1-$2").toLowerCase()}.geojson`;
  const outputPath = resolve(outputDirectory, outputName);

  writeFileSync(outputPath, JSON.stringify(filtered));
  console.log(`${sourceName}: retained ${features.length}/${source.features.length} features`);
}

console.log(`Filtered layers to ${parcelIds.size} parcel IDs from SubSample.geojson.`);
