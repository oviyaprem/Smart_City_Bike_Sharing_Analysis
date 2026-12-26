"""Generates the Power BI Project (PBIP) for the Smart City Bike Sharing dashboard.

Run:  python build_pbip.py   -> open powerbi/Smart_City_Bike_Sharing.pbip in Power BI Desktop
"""
import json
import shutil
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
OUT = ROOT / "powerbi"
NAME = "Smart_City_Bike_Sharing"
REP = OUT / f"{NAME}.Report"
SEM = OUT / f"{NAME}.SemanticModel"
for d in (REP, SEM):
    if d.exists():
        shutil.rmtree(d)


def write(path, content):
    path.parent.mkdir(parents=True, exist_ok=True)
    if not isinstance(content, str):
        content = json.dumps(content, indent=2)
    path.write_text(content, encoding="utf-8")


def q(name):
    return f"'{name}'" if any(ch in name for ch in " %-()/") else name


def indent(text, tabs):
    return "\n".join("\t" * tabs + line if line else "" for line in text.strip("\n").split("\n"))


FACT = "FactStationStatus"

# ================================================================ Power Query (M)
clean_m = r'''
let
    Source = Excel.Workbook(File.Contents(DataFolder & "bike-stations-sharing-data.xlsx"), null, true),
    Sheet = Source{[Item="Feuil1", Kind="Sheet"]}[Data],
    Promoted = Table.PromoteHeaders(Sheet, [PromoteAllScalars=true]),
    Typed = Table.TransformColumnTypes(Promoted, {{"number", Int64.Type}, {"name", type text}, {"address", type text}, {"position", type text}, {"banking", type logical}, {"bonus", type logical}, {"status", type text}, {"Contract Name", type text}, {"Bike Stands", Int64.Type}, {"Available Bike Stands", Int64.Type}, {"Available Bikes", Int64.Type}, {"Last Update", type text}}),
    Trimmed = Table.TransformColumns(Typed, {{"name", each Text.Trim(Text.Clean(_)), type text}, {"address", each Text.Trim(Text.Clean(_)), type text}, {"status", each Text.Proper(Text.Trim(_)), type text}, {"Contract Name", Text.Trim, type text}}),
    RemovedDuplicates = Table.Distinct(Trimmed),
    RemovedBlankRows = Table.SelectRows(RemovedDuplicates, each [Contract Name] <> null and [Bike Stands] <> null),
    Renamed = Table.RenameColumns(RemovedBlankRows, {{"number", "Station Number"}, {"name", "Station Name"}, {"address", "Address"}, {"banking", "Banking"}, {"bonus", "Bonus"}, {"status", "Status"}, {"Available Bike Stands", "Free Docks"}, {"Bike Stands", "Total Docks"}}),
    SplitPosition = Table.SplitColumn(Renamed, "position", Splitter.SplitTextByDelimiter(","), {"Latitude", "Longitude"}),
    Coordinates = Table.TransformColumns(SplitPosition, {{"Latitude", each Number.FromText(Text.Trim(_), "en-US"), type number}, {"Longitude", each Number.FromText(Text.Trim(_), "en-US"), type number}}),
    ReportDate = Table.AddColumn(Coordinates, "Report Date", each Date.From(DateTimeZone.FromText([Last Update])), type date),
    RemovedRawDate = Table.RemoveColumns(ReportDate, {"Last Update"}),
    YesNo = Table.TransformColumns(RemovedRawDate, {{"Banking", each if _ then "Yes" else "No", type text}, {"Bonus", each if _ then "Yes" else "No", type text}}),
    OfflineDocks = Table.AddColumn(YesNo, "Offline Docks", each List.Max({0, [Total Docks] - [Available Bikes] - [Free Docks]}), Int64.Type),
    MergedCity = Table.NestedJoin(OfflineDocks, {"Contract Name"}, CityLookup, {"contract_name"}, "Lookup", JoinKind.LeftOuter),
    Expanded = Table.ExpandTableColumn(MergedCity, "Lookup", {"city", "country", "city_latitude", "city_longitude"}, {"City", "Country", "City Latitude", "City Longitude"}),
    LocationCheck = Table.AddColumn(Expanded, "Location Check", each if [City Latitude] = null then "No city centre" else if Number.Abs([Latitude] - [City Latitude]) <= 0.5 and Number.Abs([Longitude] - [City Longitude]) <= 0.7 then "Valid" else "Check coordinates", type text),
    Keyed = Table.AddIndexColumn(Table.Sort(LocationCheck, {{"City", Order.Ascending}, {"Station Number", Order.Ascending}, {"Station Name", Order.Ascending}}), "StationKey", 1, 1, Int64.Type)
in
    Keyed
'''

lookup_m = r'''
let
    Source = Csv.Document(File.Contents(DataFolder & "city_lookup.csv"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Typed = Table.TransformColumnTypes(Promoted, {{"contract_name", type text}, {"city", type text}, {"country", type text}, {"city_latitude", type number}, {"city_longitude", type number}}, "en-US")
in
    Typed
'''

city_m = r'''
let
    Source = Table.Distinct(Table.SelectColumns(Stations_Clean, {"City", "Country", "Contract Name", "City Latitude", "City Longitude"})),
    Sorted = Table.Sort(Source, {{"City", Order.Ascending}}),
    Keyed = Table.AddIndexColumn(Sorted, "CityKey", 1, 1, Int64.Type)
in
    Keyed
'''

station_m = r'''
let
    Source = Table.SelectColumns(Stations_Clean, {"StationKey", "Station Number", "Station Name", "Address", "Latitude", "Longitude", "Banking", "Bonus", "Location Check"}),
    SizeSource = Table.NestedJoin(Source, {"StationKey"}, Table.SelectColumns(Stations_Clean, {"StationKey", "Total Docks"}), {"StationKey"}, "S", JoinKind.Inner),
    Expanded = Table.ExpandTableColumn(SizeSource, "S", {"Total Docks"}, {"Docks"}),
    SizeBand = Table.AddColumn(Expanded, "Station Size", each if [Docks] < 15 then "Small (under 15)" else if [Docks] < 25 then "Medium (15-24)" else "Large (25+)", type text),
    Result = Table.RemoveColumns(SizeBand, {"Docks"})
in
    Result
'''

status_m = r'''
let
    Source = Table.Distinct(Table.SelectColumns(Stations_Clean, {"Status"})),
    Sorted = Table.Sort(Source, {{"Status", Order.Descending}}),
    Keyed = Table.AddIndexColumn(Sorted, "StatusKey", 1, 1, Int64.Type)
in
    Keyed
'''

fact_m = r'''
let
    Source = Stations_Clean,
    JoinCity = Table.NestedJoin(Source, {"Contract Name"}, DimCity, {"Contract Name"}, "C", JoinKind.LeftOuter),
    CityKey = Table.ExpandTableColumn(JoinCity, "C", {"CityKey"}),
    JoinStatus = Table.NestedJoin(CityKey, {"Status"}, DimStatus, {"Status"}, "T", JoinKind.LeftOuter),
    StatusKey = Table.ExpandTableColumn(JoinStatus, "T", {"StatusKey"}),
    Selected = Table.SelectColumns(StatusKey, {"StationKey", "CityKey", "StatusKey", "Report Date", "Total Docks", "Available Bikes", "Free Docks", "Offline Docks"})
in
    Selected
'''

folder = "C:\\Users\\Public\\Documents\\BikeSharing\\"  # change the DataFolder parameter to where the two data files are
expressions = [
    f'expression DataFolder = "{folder}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]\n',
    "expression CityLookup =\n" + indent(lookup_m, 2) + "\n",
    "expression Stations_Clean =\n" + indent(clean_m, 2) + "\n",
]
write(SEM / "definition" / "expressions.tmdl", "\n".join(expressions))


# ================================================================ tables
def column(name, dtype, summ="none", fmt=None, extra=(), source=None):
    lines = [f"\tcolumn {q(name)}", f"\t\tdataType: {dtype}"]
    if fmt:
        lines.append(f"\t\tformatString: {fmt}")
    lines += [f"\t\t{e}" for e in extra]
    lines += [f"\t\tsummarizeBy: {summ}", f"\t\tsourceColumn: {source or name}", ""]
    return "\n".join(lines)


def m_table(name, cols, m, extra_blocks=()):
    body = [f"table {q(name)}", ""] + cols + list(extra_blocks)
    body += [f"\tpartition {q(name)} = m", "\t\tmode: import", "\t\tsource =", indent(m, 4), ""]
    write(SEM / "definition" / "tables" / f"{name}.tmdl", "\n".join(body))


measures = [
    ("Total Stations", f"COUNTROWS ( {FACT} )", "#,0"),
    ("Docks Total", f"SUM ( {FACT}[Total Docks] )", "#,0"),
    ("Bikes Available", f"SUM ( {FACT}[Available Bikes] )", "#,0"),
    ("Docks Free", f"SUM ( {FACT}[Free Docks] )", "#,0"),
    ("Docks Offline", f"SUM ( {FACT}[Offline Docks] )", "#,0"),
    ("Availability Rate", "DIVIDE ( [Bikes Available], [Docks Total] )", "0.0%"),
    ("Offline Dock Rate", "DIVIDE ( [Docks Offline], [Docks Total] )", "0.0%"),
    ("Closed Stations", 'CALCULATE ( [Total Stations], DimStatus[Status] = "Closed" ) + 0', "#,0"),
    ("Closed Station %", "DIVIDE ( [Closed Stations], [Total Stations] )", "0.0%"),
    ("Empty Open Stations",
     f'CALCULATE ( [Total Stations], FILTER ( {FACT}, {FACT}[Available Bikes] = 0 ), DimStatus[Status] = "Open" ) + 0', "#,0"),
    ("Empty Station %",
     'DIVIDE ( [Empty Open Stations], CALCULATE ( [Total Stations], DimStatus[Status] = "Open" ) )', "0.0%"),
    ("Mean Bikes per Station", f"AVERAGE ( {FACT}[Available Bikes] )", "0.00"),
    ("Median Bikes per Station", f"MEDIAN ( {FACT}[Available Bikes] )", "0.0"),
    ("Std Dev of Bikes", f"STDEV.P ( {FACT}[Available Bikes] )", "0.00"),
    ("Updates YoY Change %",
     "VAR y = SELECTEDVALUE ( DimDate[Year] ) VAR prev = CALCULATE ( [Total Stations], FILTER ( ALL ( DimDate ), DimDate[Year] = y - 1 ) ) "
     "RETURN IF ( NOT ISBLANK ( y ), DIVIDE ( [Total Stations] - prev, prev ) )", "0.0%"),
    ("City Rank by Availability", "IF ( HASONEVALUE ( DimCity[City] ), RANKX ( ALL ( DimCity ), [Availability Rate], , DESC, DENSE ) )", "0"),
]

measure_blocks = []
for n, e, f in measures:
    measure_blocks.append(f"\tmeasure {q(n)} = {e}\n\t\tformatString: {f}\n")

fact_cols = [
    column("StationKey", "int64", extra=("isHidden",)),
    column("CityKey", "int64", extra=("isHidden",)),
    column("StatusKey", "int64", extra=("isHidden",)),
    column("Report Date", "dateTime", fmt="dd-mmm-yyyy"),
    column("Total Docks", "int64", "sum", "#,0"),
    column("Available Bikes", "int64", "sum", "#,0"),
    column("Free Docks", "int64", "sum", "#,0"),
    column("Offline Docks", "int64", "sum", "#,0"),
]
band = f'''	column 'Availability Band' =
			VAR r = DIVIDE ( {FACT}[Available Bikes], {FACT}[Total Docks] )
			RETURN SWITCH ( TRUE (), {FACT}[Available Bikes] = 0, "1 Empty", r < 0.25, "2 Low", r < 0.75, "3 Medium", "4 High" )
		dataType: string
		summarizeBy: none
'''
m_table(FACT, fact_cols, fact_m, [band] + measure_blocks)

perf = '''	column Performance =
			VAR a = [Availability Rate]
			VAR c = [Closed Station %]
			RETURN IF ( a < 0.15 || c > 0.25, "Underperforming", IF ( a < 0.35, "Watch", "Healthy" ) )
		dataType: string
		summarizeBy: none
'''
m_table("DimCity", [
    column("CityKey", "int64", extra=("isKey",)),
    column("City", "string", extra=("dataCategory: City",)),
    column("Country", "string", extra=("dataCategory: Country",)),
    column("Contract Name", "string"),
    column("City Latitude", "double", extra=("dataCategory: Latitude",)),
    column("City Longitude", "double", extra=("dataCategory: Longitude",)),
], city_m, [perf])

m_table("DimStation", [
    column("StationKey", "int64", extra=("isKey",)),
    column("Station Number", "int64", fmt="0"),
    column("Station Name", "string"),
    column("Address", "string"),
    column("Latitude", "double", extra=("dataCategory: Latitude",)),
    column("Longitude", "double", extra=("dataCategory: Longitude",)),
    column("Banking", "string"),
    column("Bonus", "string"),
    column("Location Check", "string"),
    column("Station Size", "string"),
], station_m)

m_table("DimStatus", [column("Status", "string"), column("StatusKey", "int64", extra=("isKey",))], status_m)

date_tbl = f'''table DimDate
	dataCategory: Time

	column Date
		dataType: dateTime
		isKey
		formatString: dd-mmm-yyyy
		summarizeBy: none
		isNameInferred
		sourceColumn: [Date]

	column Year
		dataType: int64
		formatString: 0
		summarizeBy: none
		sourceColumn: [Year]

	column Quarter
		dataType: string
		summarizeBy: none
		sourceColumn: [Quarter]

	column 'Month No'
		dataType: int64
		formatString: 0
		summarizeBy: none
		sourceColumn: [Month No]

	column Month
		dataType: string
		sortByColumn: 'Month No'
		summarizeBy: none
		sourceColumn: [Month]

	partition DimDate = calculated
		mode: import
		source =
				ADDCOLUMNS (
				    CALENDAR ( DATE ( YEAR ( MIN ( {FACT}[Report Date] ) ), 1, 1 ), DATE ( YEAR ( MAX ( {FACT}[Report Date] ) ), 12, 31 ) ),
				    "Year", YEAR ( [Date] ),
				    "Quarter", "Q" & ROUNDUP ( MONTH ( [Date] ) / 3, 0 ),
				    "Month No", MONTH ( [Date] ),
				    "Month", FORMAT ( [Date], "mmm" )
				)
'''
write(SEM / "definition" / "tables" / "DimDate.tmdl", date_tbl)

rels = [("StationKey", "DimStation", "StationKey"), ("CityKey", "DimCity", "CityKey"),
        ("StatusKey", "DimStatus", "StatusKey"), ("'Report Date'", "DimDate", "Date")]
write(SEM / "definition" / "relationships.tmdl",
      "\n".join(f"relationship rel_{t}\n\tfromColumn: {FACT}.{a}\n\ttoColumn: {t}.{b}\n" for a, t, b in rels))

tables = [FACT, "DimCity", "DimStation", "DimStatus", "DimDate"]
write(SEM / "definition" / "model.tmdl",
      "model Model\n\tculture: en-US\n\tdefaultPowerBIDataSourceVersion: powerBI_V3\n\tdiscourageImplicitMeasures\n\n"
      "annotation __PBI_TimeIntelligenceEnabled = 0\n\n" + "".join(f"ref table {t}\n" for t in tables))
write(SEM / "definition" / "database.tmdl", "database\n\tcompatibilityLevel: 1567\n")
write(SEM / "definition.pbism", {"version": "4.0", "settings": {}})

# ================================================================ report
SCHEMA = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition"
write(OUT / f"{NAME}.pbip", {"version": "1.0", "artifacts": [{"report": {"path": f"{NAME}.Report"}}],
                             "settings": {"enableAutoRecovery": True}})
write(REP / "definition.pbir", {"version": "4.0", "datasetReference": {"byPath": {"path": f"../{NAME}.SemanticModel"}}})
write(REP / "definition" / "version.json", {"$schema": f"{SCHEMA}/versionMetadata/1.0.0/schema.json", "version": "2.0.0"})
write(REP / "definition" / "report.json", {
    "$schema": f"{SCHEMA}/report/3.0.0/schema.json",
    "themeCollection": {"baseTheme": {"name": "CY24SU10", "reportVersionAtImport":
                                      {"visual": "2.0.0", "report": "3.0.0", "page": "2.0.0"},
                                      "type": "SharedResources"}},
    "settings": {"useStylableVisualContainerHeader": True},
})


def lit(v):
    return {"expr": {"Literal": {"Value": v}}}


def s(text):
    return lit("'" + text.replace("'", "''") + "'")


def color(hexv):
    return {"solid": {"color": lit(f"'{hexv}'")}}


def col(t, c):
    return {"Column": {"Expression": {"SourceRef": {"Entity": t}}, "Property": c}}


def avg(t, c):
    return {"Aggregation": {"Expression": col(t, c), "Function": 1}}


def mea(m):
    return {"Measure": {"Expression": {"SourceRef": {"Entity": FACT}}, "Property": m}}


def proj(f):
    if "Aggregation" in f:
        c = f["Aggregation"]["Expression"]["Column"]
        t, p = c["Expression"]["SourceRef"]["Entity"], c["Property"]
        return {"field": f, "queryRef": f"Average({t}.{p})", "nativeQueryRef": f"Average of {p}"}
    kind = "Column" if "Column" in f else "Measure"
    t, p = f[kind]["Expression"]["SourceRef"]["Entity"], f[kind]["Property"]
    return {"field": f, "queryRef": f"{t}.{p}", "nativeQueryRef": p, "active": True}


NAVY = "#14532D"


def container(name, x, y, w, h, z, v):
    return {"$schema": f"{SCHEMA}/visualContainer/2.0.0/schema.json", "name": name,
            "position": {"x": x, "y": y, "z": z, "height": h, "width": w, "tabOrder": z}, "visual": v}


def visual(name, vtype, x, y, w, h, roles, title=None, objects=None, sort=None, z=1000):
    v = {"visualType": vtype,
         "query": {"queryState": {r: {"projections": [proj(f) for f in fs]} for r, fs in roles.items()}},
         "drillFilterOtherVisuals": True}
    if sort:
        v["query"]["sortDefinition"] = {"sort": [{"field": sort[0], "direction": sort[1]}], "isDefaultSort": True}
    if objects:
        v["objects"] = objects
    vco = {"background": [{"properties": {"show": lit("true"), "color": color("#FFFFFF")}}],
           "border": [{"properties": {"show": lit("true"), "color": color("#D6DCD8"), "radius": lit("8D")}}]}
    vco["title"] = [{"properties": {"show": lit("true"), "text": s(title), "fontSize": lit("11D"), "bold": lit("true"),
                                    "fontColor": color(NAVY)}}] if title else [{"properties": {"show": lit("false")}}]
    v["visualContainerObjects"] = vco
    return container(name, x, y, w, h, z, v)


def labels(**extra):
    props = {"show": lit("true")}
    props.update({k: lit(v) for k, v in extra.items()})
    return {"labels": [{"properties": props}]}


def textbox(name, title, sub):
    return container(name, 0, 0, 1280, 70, 2000, {"visualType": "textbox", "objects": {"general": [{"properties": {"paragraphs": [
        {"textRuns": [{"value": title, "textStyle": {"fontWeight": "bold", "fontSize": "18pt", "color": "#FFFFFF"}}]},
        {"textRuns": [{"value": sub, "textStyle": {"fontSize": "10pt", "color": "#DCEFE2"}}]},
    ]}}]}, "visualContainerObjects": {
        "background": [{"properties": {"show": lit("true"), "color": color(NAVY)}}],
        "border": [{"properties": {"show": lit("false")}}]}})


def navigator(name):
    return container(name, 900, 18, 364, 36, 3000, {"visualType": "pageNavigator", "objects": {
        "fill": [{"properties": {"show": lit("true"), "fillColor": color("#2F7D4F"), "transparency": lit("0D")}, "selector": {"id": "default"}},
                 {"properties": {"fillColor": color("#FFFFFF")}, "selector": {"id": "selected"}}],
        "text": [{"properties": {"show": lit("true"), "fontColor": color("#FFFFFF"), "fontSize": lit("10D"), "bold": lit("true")}, "selector": {"id": "default"}},
                 {"properties": {"fontColor": color(NAVY)}, "selector": {"id": "selected"}}],
        "outline": [{"properties": {"show": lit("false")}, "selector": {"id": "default"}}],
    }, "visualContainerObjects": {"background": [{"properties": {"show": lit("false")}}],
                                  "border": [{"properties": {"show": lit("false")}}],
                                  "title": [{"properties": {"show": lit("false")}}]}})


def card(name, x, measure, label):
    v = visual(name, "card", x, 146, 243, 86, {"Values": [mea(measure)]}, objects={
        "labels": [{"properties": {"fontSize": lit("22D"), "color": color(NAVY), "labelDisplayUnits": lit("1D")}}],
        "categoryLabels": [{"properties": {"show": lit("true"), "fontSize": lit("10D")}}]}, z=1500)
    v["visual"]["query"]["queryState"]["Values"]["projections"][0]["displayName"] = label
    return v


def slicers(prefix):
    items = [("DimCity", "Country", "Country"), ("DimCity", "City", "City"),
             ("DimStatus", "Status", "Station Status"), ("DimStation", "Banking", "Card Payment")]
    return [visual(f"{prefix}slicer{i}", "slicer", 16 + i * 314, 74, 306, 68, {"Values": [col(t, c)]}, title=title,
                   objects={"data": [{"properties": {"mode": s("Dropdown")}}], "header": [{"properties": {"show": lit("false")}}]}, z=1600)
            for i, (t, c, title) in enumerate(items)]


pages = []


def page(pid, display, visuals_):
    pages.append(pid)
    base = REP / "definition" / "pages" / pid
    write(base / "page.json", {"$schema": f"{SCHEMA}/page/2.0.0/schema.json", "name": pid, "displayName": display,
                               "displayOption": "FitToPage", "height": 720, "width": 1280,
                               "objects": {"background": [{"properties": {"color": color("#F2F6F3"), "transparency": lit("0D")}}]}})
    for vv in visuals_:
        write(base / "visuals" / vv["name"] / "visual.json", vv)


def cards(prefix, items):
    return [card(f"{prefix}card{i}", 16 + i * 251, m, l) for i, (m, l) in enumerate(items)]


# ---- Page 1
p1 = [textbox("title1", "Smart City Bike Sharing - Network Overview",
              "2,856 stations in 25 contract cities | single snapshot of station status"), navigator("nav1")]
p1 += slicers("a")
p1 += cards("a", [("Total Stations", "Stations"), ("Docks Total", "Docks"), ("Bikes Available", "Bikes Available"),
                  ("Availability Rate", "Availability Rate"), ("Closed Station %", "Closed Stations %")])
p1 += [
    visual("bycity", "clusteredBarChart", 16, 240, 400, 470, {"Category": [col("DimCity", "City")], "Y": [mea("Total Stations")]},
           title="Stations by City", objects=labels(), sort=(mea("Total Stations"), "Descending")),
    visual("availcity", "clusteredColumnChart", 424, 240, 840, 228, {"Category": [col("DimCity", "City")], "Y": [mea("Availability Rate")]},
           title="Availability Rate by City (bikes / docks)", objects=labels(), sort=(mea("Availability Rate"), "Descending")),
    visual("map", "map", 424, 476, 330, 234, {"Category": [col("DimCity", "City")], "Y": [avg("DimCity", "City Latitude")],
                                              "X": [avg("DimCity", "City Longitude")], "Size": [mea("Bikes Available")]},
           title="Bikes Available by City"),
    visual("status", "donutChart", 762, 476, 230, 234, {"Category": [col("DimStatus", "Status")], "Y": [mea("Total Stations")]},
           title="Station Status", objects={"labels": [{"properties": {"show": lit("true"), "labelStyle": s("Category, percent of total")}}]}),
    visual("band", "clusteredBarChart", 1000, 476, 264, 234, {"Category": [col(FACT, "Availability Band")], "Y": [mea("Total Stations")]},
           title="Stations by Availability Band", objects=labels(labelDisplayUnits="1D"), sort=(col(FACT, "Availability Band"), "Ascending")),
]
page("overview", "Network Overview", p1)

# ---- Page 2
p2 = [textbox("title2", "Smart City Bike Sharing - City Performance",
              "Which cities are underperforming, and how reliable is the data"), navigator("nav2")]
p2 += slicers("b")
p2 += cards("b", [("Offline Dock Rate", "Offline Dock Rate"), ("Empty Station %", "Empty Open Stations %"),
                  ("Mean Bikes per Station", "Mean Bikes / Station"), ("Median Bikes per Station", "Median Bikes / Station"),
                  ("Std Dev of Bikes", "Std Dev of Bikes")])
p2 += [
    visual("score", "tableEx", 16, 240, 880, 268, {"Values": [
        col("DimCity", "City"), col("DimCity", "Country"), mea("Total Stations"), mea("Availability Rate"), mea("Closed Station %"),
        mea("Empty Station %"), mea("Offline Dock Rate"), col("DimCity", "Performance")]},
           title="City Scorecard (lowest availability first)", sort=(mea("Availability Rate"), "Ascending")),
    visual("scatter", "scatterChart", 904, 240, 360, 268, {"Category": [col("DimCity", "City")], "X": [mea("Availability Rate")],
                                                          "Y": [mea("Closed Station %")], "Size": [mea("Docks Total")]},
           title="Availability vs Closed Stations (bubble = docks)"),
    visual("offline", "clusteredBarChart", 16, 516, 420, 194, {"Category": [col("DimCity", "City")], "Y": [mea("Docks Offline")]},
           title="Offline Docks by City", objects=labels(), sort=(mea("Docks Offline"), "Descending")),
    visual("country", "barChart", 444, 516, 420, 194, {"Category": [col("DimCity", "Country")],
                                                            "Y": [mea("Bikes Available"), mea("Docks Free"), mea("Docks Offline")]},
           title="Dock Usage by Country", sort=(mea("Bikes Available"), "Descending")),
    visual("fresh", "clusteredColumnChart", 872, 516, 392, 194, {"Category": [col("DimDate", "Year")], "Y": [mea("Total Stations")]},
           title="Data Freshness: stations by last-update year", objects=labels(labelDisplayUnits="1D"),
           sort=(col("DimDate", "Year"), "Ascending")),
]
page("performance", "City Performance", p2)

write(REP / "definition" / "pages" / "pages.json",
      {"$schema": f"{SCHEMA}/pagesMetadata/1.0.0/schema.json", "pageOrder": pages, "activePageName": pages[0]})
print("PBIP written to", OUT / f"{NAME}.pbip")
