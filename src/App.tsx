import React, { useState, useCallback, useMemo, useEffect } from "react";
import { MapContainer, TileLayer, GeoJSON, useMap } from "react-leaflet";
import * as L from "leaflet";
import * as XLSX from "xlsx";
import { 
  Upload, 
  Map as MapIcon, 
  Table as TableIcon, 
  Settings2, 
  ChevronRight, 
  Info,
  Download,
  Layers,
  Palette
} from "lucide-react";
import { cn } from "@/src/lib/utils";
import { scaleSequential } from "d3-scale";
import { 
  interpolateYlOrRd, 
  interpolateViridis, 
  interpolateMagma, 
  interpolateInferno, 
  interpolatePlasma, 
  interpolateBlues, 
  interpolateGreens, 
  interpolateReds,
  interpolatePurples,
  interpolateOranges
} from "d3-scale-chromatic";

const COLOR_PALETTES = {
  "Yellow-Orange-Red": interpolateYlOrRd,
  "Viridis": interpolateViridis,
  "Magma": interpolateMagma,
  "Inferno": interpolateInferno,
  "Plasma": interpolatePlasma,
  "Blues": interpolateBlues,
  "Greens": interpolateGreens,
  "Reds": interpolateReds,
  "Purples": interpolatePurples,
  "Oranges": interpolateOranges
};

// Fix Leaflet icon issue
// @ts-ignore
delete L.Icon.Default.prototype._getIconUrl;
L.Icon.Default.mergeOptions({
  iconRetinaUrl: "https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.7.1/images/marker-icon-2x.png",
  iconUrl: "https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.7.1/images/marker-icon.png",
  shadowUrl: "https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.7.1/images/marker-shadow.png",
});

interface ExcelRow {
  [key: string]: any;
}

interface Mapping {
  geoKey: string;
  excelKey: string;
  valueKey: string;
}

// Helper to fit map to GeoJSON bounds
function FitBounds({ data }: { data: any }) {
  const map = useMap();
  useEffect(() => {
    if (data) {
      const layer = L.geoJSON(data);
      map.fitBounds(layer.getBounds());
    }
  }, [data, map]);
  return null;
}

export default function App() {
  const [geoData, setGeoData] = useState<any>(null);
  const [excelData, setExcelData] = useState<ExcelRow[]>([]);
  const [excelColumns, setExcelColumns] = useState<string[]>([]);
  const [geoProperties, setGeoProperties] = useState<string[]>([]);
  const [mapping, setMapping] = useState<Mapping>({
    geoKey: "",
    excelKey: "",
    valueKey: "",
  });
  const [activeTab, setActiveTab] = useState<"upload" | "map">("upload");
  const [mapTitle, setMapTitle] = useState<string>("My Interactive Map");
  const [colorPalette, setColorPalette] = useState<keyof typeof COLOR_PALETTES>("Yellow-Orange-Red");
  const [borderWidth, setBorderWidth] = useState<number>(1);

  // Handle GeoJSON Upload
  const handleGeoUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const json = JSON.parse(event.target?.result as string);
        setGeoData(json);
        
        // Extract properties from the first feature
        if (json.features && json.features.length > 0) {
          const props = Object.keys(json.features[0].properties || {});
          setGeoProperties(props);
          if (props.length > 0) setMapping(prev => ({ ...prev, geoKey: props[0] }));
        }
      } catch (err) {
        console.error("Error parsing GeoJSON", err);
        alert("Invalid GeoJSON file");
      }
    };
    reader.readAsText(file);
  };

  // Handle Excel Upload
  const handleExcelUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (event) => {
      const data = new Uint8Array(event.target?.result as ArrayBuffer);
      const workbook = XLSX.read(data, { type: "array" });
      const sheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[sheetName];
      const json = XLSX.utils.sheet_to_json(worksheet) as ExcelRow[];
      
      setExcelData(json);
      if (json.length > 0) {
        const cols = Object.keys(json[0]);
        setExcelColumns(cols);
        setMapping(prev => ({ 
          ...prev, 
          excelKey: cols[0],
          valueKey: cols[1] || cols[0]
        }));
      }
    };
    reader.readAsArrayBuffer(file);
  };

  // Create a lookup map for faster data access
  const dataLookup = useMemo(() => {
    const lookup = new Map<string, number>();
    if (!mapping.excelKey || !mapping.valueKey) return lookup;

    excelData.forEach(row => {
      const key = String(row[mapping.excelKey]).toLowerCase().trim();
      const val = parseFloat(row[mapping.valueKey]);
      if (!isNaN(val)) {
        lookup.set(key, val);
      }
    });
    return lookup;
  }, [excelData, mapping.excelKey, mapping.valueKey]);

  // Calculate stats for color scale
  const stats = useMemo(() => {
    const values = Array.from(dataLookup.values()) as number[];
    if (values.length === 0) return { min: 0, max: 1 };
    return {
      min: Math.min(...values),
      max: Math.max(...values),
    };
  }, [dataLookup]);

  const colorScale = useMemo(() => {
    const interpolator = COLOR_PALETTES[colorPalette];
    return scaleSequential(interpolator).domain([stats.min, stats.max]);
  }, [stats, colorPalette]);

  const getStyle = useCallback((feature: any) => {
    const key = String(feature.properties[mapping.geoKey]).toLowerCase().trim();
    const value = dataLookup.get(key);
    
    return {
      fillColor: value !== undefined ? colorScale(value) : "#f3f4f6",
      weight: borderWidth,
      opacity: 1,
      color: "#6b7280",
      fillOpacity: 0.8,
    };
  }, [dataLookup, mapping.geoKey, colorScale, borderWidth]);

  const onEachFeature = (feature: any, layer: L.Layer) => {
    const key = String(feature.properties[mapping.geoKey]).toLowerCase().trim();
    const value = dataLookup.get(key);
    const label = feature.properties[mapping.geoKey];

    layer.bindTooltip(`
      <div class="p-2 font-sans">
        <div class="font-bold text-gray-900">${label}</div>
        <div class="text-xs text-gray-500">${mapping.valueKey}: ${value !== undefined ? value.toLocaleString() : "No data"}</div>
      </div>
    `, { sticky: true });

    layer.on({
      mouseover: (e) => {
        const l = e.target;
        l.setStyle({
          fillOpacity: 1,
          weight: 2,
          color: "#374151"
        });
      },
      mouseout: (e) => {
        const l = e.target;
        l.setStyle({
          fillOpacity: 0.8,
          weight: 1,
          color: "#6b7280"
        });
      }
    });
  };

  return (
    <div className="min-h-screen bg-[#F8F9FA] text-[#1A1A1A] font-sans selection:bg-orange-100">
      {/* Header */}
      <header className="sticky top-0 z-50 bg-white border-b border-gray-200 px-6 py-4 flex items-center justify-between shadow-sm">
        <div className="flex items-center gap-3">
          <div className="w-10 h-10 bg-orange-600 rounded-xl flex items-center justify-center text-white shadow-lg shadow-orange-200">
            <MapIcon size={24} />
          </div>
          <div>
            <h1 className="text-xl font-bold tracking-tight">GeoData Map Generator</h1>
            <p className="text-xs text-gray-500 font-medium uppercase tracking-wider">Visual Intelligence Tool</p>
          </div>
        </div>
        
        <nav className="flex items-center gap-1 bg-gray-100 p-1 rounded-lg">
          <button 
            onClick={() => setActiveTab("upload")}
            className={cn(
              "px-4 py-2 text-sm font-semibold rounded-md transition-all duration-200",
              activeTab === "upload" ? "bg-white text-orange-600 shadow-sm" : "text-gray-500 hover:text-gray-700"
            )}
          >
            1. Data Setup
          </button>
          <button 
            onClick={() => setActiveTab("map")}
            disabled={!geoData}
            className={cn(
              "px-4 py-2 text-sm font-semibold rounded-md transition-all duration-200 disabled:opacity-50 disabled:cursor-not-allowed",
              activeTab === "map" ? "bg-white text-orange-600 shadow-sm" : "text-gray-500 hover:text-gray-700"
            )}
          >
            2. Visualize
          </button>
        </nav>
      </header>

      <main className="max-w-7xl mx-auto p-6">
        {activeTab === "upload" ? (
          <div className="grid grid-cols-1 lg:grid-cols-12 gap-8">
            {/* Left Column: Uploaders */}
            <div className="lg:col-span-8 space-y-8">
              {/* GeoJSON Upload */}
              <section className="bg-white rounded-2xl border border-gray-200 p-8 shadow-sm hover:shadow-md transition-shadow">
                <div className="flex items-center gap-3 mb-6">
                  <div className="p-2 bg-blue-50 text-blue-600 rounded-lg">
                    <Layers size={20} />
                  </div>
                  <h2 className="text-lg font-bold">Step 1: Upload Boundaries</h2>
                </div>
                
                <div className={cn(
                  "relative border-2 border-dashed rounded-xl p-10 text-center transition-all",
                  geoData ? "border-green-200 bg-green-50" : "border-gray-200 hover:border-orange-400 bg-gray-50"
                )}>
                  <input 
                    type="file" 
                    accept=".geojson,.json" 
                    onChange={handleGeoUpload}
                    className="absolute inset-0 w-full h-full opacity-0 cursor-pointer"
                  />
                  <div className="flex flex-col items-center gap-4">
                    <div className={cn(
                      "w-16 h-16 rounded-full flex items-center justify-center",
                      geoData ? "bg-green-100 text-green-600" : "bg-white text-gray-400 shadow-sm"
                    )}>
                      {geoData ? <Info size={32} /> : <Upload size={32} />}
                    </div>
                    <div>
                      <p className="font-bold text-gray-900">
                        {geoData ? "GeoJSON Loaded Successfully" : "Drop your GeoJSON file here"}
                      </p>
                      <p className="text-sm text-gray-500 mt-1">
                        {geoData ? `${geoData.features.length} regions detected` : "Click to browse or drag and drop"}
                      </p>
                    </div>
                  </div>
                </div>
              </section>

              {/* Excel Upload */}
              <section className="bg-white rounded-2xl border border-gray-200 p-8 shadow-sm hover:shadow-md transition-shadow">
                <div className="flex items-center gap-3 mb-6">
                  <div className="p-2 bg-purple-50 text-purple-600 rounded-lg">
                    <TableIcon size={20} />
                  </div>
                  <h2 className="text-lg font-bold">Step 2: Upload Data Table</h2>
                </div>
                
                <div className={cn(
                  "relative border-2 border-dashed rounded-xl p-10 text-center transition-all",
                  excelData.length > 0 ? "border-green-200 bg-green-50" : "border-gray-200 hover:border-orange-400 bg-gray-50"
                )}>
                  <input 
                    type="file" 
                    accept=".xlsx,.xls,.csv" 
                    onChange={handleExcelUpload}
                    className="absolute inset-0 w-full h-full opacity-0 cursor-pointer"
                  />
                  <div className="flex flex-col items-center gap-4">
                    <div className={cn(
                      "w-16 h-16 rounded-full flex items-center justify-center",
                      excelData.length > 0 ? "bg-green-100 text-green-600" : "bg-white text-gray-400 shadow-sm"
                    )}>
                      {excelData.length > 0 ? <Info size={32} /> : <Upload size={32} />}
                    </div>
                    <div>
                      <p className="font-bold text-gray-900">
                        {excelData.length > 0 ? "Excel Data Loaded Successfully" : "Drop your Excel or CSV file here"}
                      </p>
                      <p className="text-sm text-gray-500 mt-1">
                        {excelData.length > 0 ? `${excelData.length} rows of data found` : "Click to browse or drag and drop"}
                      </p>
                    </div>
                  </div>
                </div>
              </section>
            </div>

            {/* Right Column: Configuration */}
            <div className="lg:col-span-4">
              <aside className="bg-white rounded-2xl border border-gray-200 p-8 shadow-sm sticky top-24">
                <div className="flex items-center gap-3 mb-8">
                  <div className="p-2 bg-orange-50 text-orange-600 rounded-lg">
                    <Settings2 size={20} />
                  </div>
                  <h2 className="text-lg font-bold">Mapping Config</h2>
                </div>

                <div className="space-y-6">
                  <div>
                    <label className="block text-xs font-bold text-gray-500 uppercase tracking-wider mb-2">
                      GeoJSON Property (ID)
                    </label>
                    <select 
                      value={mapping.geoKey}
                      onChange={(e) => setMapping(prev => ({ ...prev, geoKey: e.target.value }))}
                      className="w-full bg-gray-50 border border-gray-200 rounded-xl px-4 py-3 text-sm focus:ring-2 focus:ring-orange-500 outline-none transition-all"
                    >
                      <option value="">Select Property...</option>
                      {geoProperties.map(prop => (
                        <option key={prop} value={prop}>{prop}</option>
                      ))}
                    </select>
                    <p className="text-[10px] text-gray-400 mt-1.5 px-1">This property should match the ID column in your Excel.</p>
                  </div>

                  <div className="flex justify-center py-2">
                    <ChevronRight className="text-gray-300 rotate-90 lg:rotate-0" size={24} />
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-gray-500 uppercase tracking-wider mb-2">
                      Excel ID Column
                    </label>
                    <select 
                      value={mapping.excelKey}
                      onChange={(e) => setMapping(prev => ({ ...prev, excelKey: e.target.value }))}
                      className="w-full bg-gray-50 border border-gray-200 rounded-xl px-4 py-3 text-sm focus:ring-2 focus:ring-orange-500 outline-none transition-all"
                    >
                      <option value="">Select Column...</option>
                      {excelColumns.map(col => (
                        <option key={col} value={col}>{col}</option>
                      ))}
                    </select>
                  </div>

                  <hr className="border-gray-100" />

                  <div>
                    <label className="block text-xs font-bold text-gray-500 uppercase tracking-wider mb-2">
                      Value Column (to color)
                    </label>
                    <select 
                      value={mapping.valueKey}
                      onChange={(e) => setMapping(prev => ({ ...prev, valueKey: e.target.value }))}
                      className="w-full bg-gray-50 border border-gray-200 rounded-xl px-4 py-3 text-sm focus:ring-2 focus:ring-orange-500 outline-none transition-all"
                    >
                      <option value="">Select Column...</option>
                      {excelColumns.map(col => (
                        <option key={col} value={col}>{col}</option>
                      ))}
                    </select>
                  </div>

                  <hr className="border-gray-100" />

                  <div>
                    <label className="block text-xs font-bold text-gray-500 uppercase tracking-wider mb-2">
                      Map Title
                    </label>
                    <input 
                      type="text"
                      value={mapTitle}
                      onChange={(e) => setMapTitle(e.target.value)}
                      placeholder="Enter map title..."
                      className="w-full bg-gray-50 border border-gray-200 rounded-xl px-4 py-3 text-sm focus:ring-2 focus:ring-orange-500 outline-none transition-all"
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-gray-500 uppercase tracking-wider mb-2">
                      Color Palette
                    </label>
                    <select 
                      value={colorPalette}
                      onChange={(e) => setColorPalette(e.target.value as any)}
                      className="w-full bg-gray-50 border border-gray-200 rounded-xl px-4 py-3 text-sm focus:ring-2 focus:ring-orange-500 outline-none transition-all"
                    >
                      {Object.keys(COLOR_PALETTES).map(name => (
                        <option key={name} value={name}>{name}</option>
                      ))}
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-gray-500 uppercase tracking-wider mb-2 flex justify-between">
                      Border Width <span>{borderWidth}px</span>
                    </label>
                    <input 
                      type="range"
                      min="0"
                      max="5"
                      step="0.5"
                      value={borderWidth}
                      onChange={(e) => setBorderWidth(parseFloat(e.target.value))}
                      className="w-full h-2 bg-gray-200 rounded-lg appearance-none cursor-pointer accent-orange-600"
                    />
                  </div>

                  <button 
                    onClick={() => setActiveTab("map")}
                    disabled={!geoData || !excelData.length || !mapping.geoKey || !mapping.excelKey || !mapping.valueKey}
                    className="w-full bg-orange-600 hover:bg-orange-700 disabled:bg-gray-200 text-white font-bold py-4 rounded-xl shadow-lg shadow-orange-200 transition-all duration-200 mt-4 flex items-center justify-center gap-2"
                  >
                    Generate Map
                    <ChevronRight size={18} />
                  </button>
                </div>
              </aside>
            </div>
          </div>
        ) : (
          <div className="space-y-6">
            <div className="flex items-center justify-between">
              <h2 className="text-2xl font-bold text-gray-900 tracking-tight">{mapTitle}</h2>
              <div className="text-sm text-gray-500 font-medium bg-white px-3 py-1 rounded-full border border-gray-200 shadow-sm">
                Visualizing: <span className="text-orange-600 font-bold">{mapping.valueKey}</span>
              </div>
            </div>
            
            <div className="bg-white rounded-2xl border border-gray-200 p-4 shadow-sm h-[70vh] relative overflow-hidden">
              <MapContainer 
                center={[0, 0]} 
                zoom={2} 
                className="w-full h-full rounded-xl z-0"
                scrollWheelZoom={true}
              >
                <TileLayer
                  attribution='&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a> contributors'
                  url="https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png"
                />
                {geoData && (
                  <>
                    <GeoJSON 
                      data={geoData} 
                      style={getStyle}
                      onEachFeature={onEachFeature}
                    />
                    <FitBounds data={geoData} />
                  </>
                )}
              </MapContainer>

              {/* Map Legend */}
              <div className="absolute bottom-8 right-8 z-[1000] bg-white/90 backdrop-blur-md p-4 rounded-xl border border-gray-200 shadow-xl min-w-[200px]">
                <div className="flex items-center gap-2 mb-3">
                  <Palette size={16} className="text-orange-600" />
                  <span className="text-xs font-bold uppercase tracking-widest text-gray-500">Legend</span>
                </div>
                <div className="space-y-3">
                  <div className="text-sm font-bold text-gray-900">{mapping.valueKey}</div>
                  <div 
                    className="h-3 w-full rounded-full" 
                    style={{ 
                      background: `linear-gradient(to right, ${colorScale(stats.min)}, ${colorScale((stats.min + stats.max) / 2)}, ${colorScale(stats.max)})` 
                    }} 
                  />
                  <div className="flex justify-between text-[10px] font-mono text-gray-500">
                    <span>{stats.min.toLocaleString()}</span>
                    <span>{stats.max.toLocaleString()}</span>
                  </div>
                </div>
              </div>

              {/* Map Controls Overlay */}
              <div className="absolute top-8 right-8 z-[1000] flex flex-col gap-2">
                <button 
                  onClick={() => window.print()}
                  className="p-3 bg-white hover:bg-gray-50 text-gray-700 rounded-xl border border-gray-200 shadow-lg transition-all"
                  title="Print Map"
                >
                  <Download size={20} />
                </button>
              </div>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
              <div className="bg-white p-6 rounded-2xl border border-gray-200 shadow-sm">
                <p className="text-xs font-bold text-gray-400 uppercase tracking-widest mb-1">Total Regions</p>
                <p className="text-2xl font-bold text-gray-900">{geoData?.features.length || 0}</p>
              </div>
              <div className="bg-white p-6 rounded-2xl border border-gray-200 shadow-sm">
                <p className="text-xs font-bold text-gray-400 uppercase tracking-widest mb-1">Mapped Data Points</p>
                <p className="text-2xl font-bold text-gray-900">{dataLookup.size}</p>
              </div>
              <div className="bg-white p-6 rounded-2xl border border-gray-200 shadow-sm">
                <p className="text-xs font-bold text-gray-400 uppercase tracking-widest mb-1">Average Value</p>
                <p className="text-2xl font-bold text-gray-900">
                  {dataLookup.size > 0 
                    ? ((Array.from(dataLookup.values()) as number[]).reduce((a, b) => a + b, 0) / dataLookup.size).toLocaleString(undefined, { maximumFractionDigits: 2 })
                    : 0}
                </p>
              </div>
            </div>
          </div>
        )}
      </main>

      {/* Footer */}
      <footer className="mt-12 py-8 border-t border-gray-200 text-center">
        <p className="text-sm text-gray-400 font-medium">
          &copy; 2026 GeoData Map Generator. Built for precision visualization.
        </p>
      </footer>
    </div>
  );
}
