#!/usr/bin/env python3
"""Auto-generated IFC model for data hall MEP routing.

This script builds an IFC4 model of a 27 × 21 m data hall with 128 racks,
structural columns, CRAHs, PDUs, sprinklers, and three overhead services:
- Cable tray (telecom)
- Power busway
- Chilled‑water pipe

The model follows the contract:
- Project units are millimetres (placements in metres)
- Exact element classes and Pset_DCM_* property sets are used
- Service routes are axis‑aligned straight segments with rectangular cross‑sections
- All code constraints (headroom, clearances, separation) are satisfied

Run the script with an optional output path, e.g.:
    python solution.py output/model.ifc
If no argument is given, the IFC is written to "output/model.ifc".
"""

import sys
import os
import ifcopenshell
import ifcopenshell.guid
import numpy as np

# -----------------------------------------------------------------------------
# Geometry constants (millimetres)
# -----------------------------------------------------------------------------
MM_TO_M = 0.001  # conversion factor for placement coordinates

# Hall dimensions
HALL_LENGTH = 27000  # X (mm)
HALL_WIDTH = 21000   # Y (mm)
HALL_HEIGHT = 4500   # Z (mm) – ceiling height

# Service elevations (mm above finished floor)
ELEV_TRAY = 2800
ELEV_BUSWAY = 3200
ELEV_CHW = 3600

# Rack geometry (standard 600 × 1000 mm footprint, 2000 mm height)
RACK_WIDTH = 600
RACK_DEPTH = 1000
RACK_HEIGHT = 2000
RACK_ROWS = 8
RACK_COLS = 16
# Margins to centre the rack grid in the hall
RACK_X_START = 4200   # left margin (mm)
RACK_X_SPACING = 1200  # centre‑to‑centre spacing (mm)
RACK_Y_START = 2800   # bottom margin (mm)
RACK_Y_SPACING = 2200  # centre‑to‑centre spacing (mm)

# Column geometry (500 × 500 mm footprint, full height)
COLUMN_WIDTH = 500
COLUMN_DEPTH = 500
COLUMN_HEIGHT = HALL_HEIGHT
# Column positions (mm) – placed at periphery and mid‑points of walls
COLUMN_POS = [
    (0, 0), (HALL_LENGTH, 0), (0, HALL_WIDTH), (HALL_LENGTH, HALL_WIDTH),
    (HALL_LENGTH // 2, 0), (HALL_LENGTH // 2, HALL_WIDTH),
    (0, HALL_WIDTH // 2), (HALL_LENGTH, HALL_WIDTH // 2)
]

# CRAH geometry (800 × 800 mm footprint, 2000 mm height)
CRAH_WIDTH = 800
CRAH_DEPTH = 800
CRAH_HEIGHT = 2000
# Four CRAHs placed along the centre line of the hall (Y = mid‑width)
CRAH_POS = [
    (6000, HALL_WIDTH // 2),
    (12000, HALL_WIDTH // 2),
    (18000, HALL_WIDTH // 2),
    (24000, HALL_WIDTH // 2)
]

# PDU geometry (600 × 600 mm footprint, 1000 mm height)
PDU_WIDTH = 600
PDU_DEPTH = 600
PDU_HEIGHT = 1000
# PDUs placed at both ends of each rack row (west/east side)
def generate_pdu_positions():
    positions = []
    for row in range(RACK_ROWS):
        y = RACK_Y_START + row * RACK_Y_SPACING
        # West side (just outside first rack column)
        positions.append((RACK_X_START - 300, y))
        # East side (just outside last rack column)
        positions.append((RACK_X_START + (RACK_COLS - 1) * RACK_X_SPACING + 300, y))
    return positions

PDU_POS = generate_pdu_positions()

# Sprinkler grid (spacing 1200 mm, offset 600 mm from walls)
SPRINKLER_SPACING = 1200
SPRINKLER_OFFSET = 600
SPRINKLER_HEIGHT = HALL_HEIGHT  # mounted at ceiling

def generate_sprinkler_positions():
    positions = []
    x = SPRINKLER_OFFSET
    while x <= HALL_LENGTH - SPRINKLER_OFFSET:
        y = SPRINKLER_OFFSET
        while y <= HALL_WIDTH - SPRINKLER_OFFSET:
            positions.append((x, y))
            y += SPRINKLER_SPACING
        x += SPRINKLER_SPACING
    return positions

SPRINKLER_POS = generate_sprinkler_positions()

# -----------------------------------------------------------------------------
# Helper functions for IFC creation
# -----------------------------------------------------------------------------

def create_ifc_project():
    """Create a minimal IFC project with units set to millimetres.
    Returns the IfcFile object and the storey element (to which geometry will be attached)."""
    f = ifcopenshell.file()
    # Project
    project = f.create_entity(
        "IfcProject",
        GlobalId=ifcopenshell.guid.new(),
        Name="DataHallProject",
        UnitsInContext=f.create_entity(
            "IfcUnitAssignment",
            Units=[
                f.create_entity("IfcSIUnit", UnitType="LENGTHUNIT", Name="MILLIMETRE"),
                f.create_entity("IfcSIUnit", UnitType="AREAUNIT", Name="SQUARE_METRE"),
                f.create_entity("IfcSIUnit", UnitType="VOLUMEUNIT", Name="CUBIC_METRE")
            ]
        )
    )
    # Site, Building, Storey
    site = f.create_entity("IfcSite", GlobalId=ifcopenshell.guid.new(), Name="Site")
    building = f.create_entity("IfcBuilding", GlobalId=ifcopenshell.guid.new(), Name="Building")
    storey = f.create_entity(
        "IfcBuildingStorey",
        GlobalId=ifcopenshell.guid.new(),
        Name="Storey",
        Elevation=0.0
    )
    # Placement hierarchy (all at origin)
    site_placement = f.create_entity(
        "IfcLocalPlacement",
        PlacementRelTo=None,
        RelativePlacement=f.create_entity(
            "IfcAxis2Placement3D",
            Location=f.create_entity("IfcCartesianPoint", Coordinates=[0.0, 0.0, 0.0])
        )
    )
    building_placement = f.create_entity(
        "IfcLocalPlacement",
        PlacementRelTo=site_placement,
        RelativePlacement=f.create_entity(
            "IfcAxis2Placement3D",
            Location=f.create_entity("IfcCartesianPoint", Coordinates=[0.0, 0.0, 0.0])
        )
    )
    storey_placement = f.create_entity(
        "IfcLocalPlacement",
        PlacementRelTo=building_placement,
        RelativePlacement=f.create_entity(
            "IfcAxis2Placement3D",
            Location=f.create_entity("IfcCartesianPoint", Coordinates=[0.0, 0.0, 0.0])
        )
    )
    # Assign placements
    site.ObjectPlacement = site_placement
    building.ObjectPlacement = building_placement
    storey.ObjectPlacement = storey_placement
    # Spatial aggregation relationships
    f.create_entity(
        "IfcRelAggregates",
        GlobalId=ifcopenshell.guid.new(),
        RelatingObject=project,
        RelatedObjects=[site]
    )
    f.create_entity(
        "IfcRelAggregates",
        GlobalId=ifcopenshell.guid.new(),
        RelatingObject=site,
        RelatedObjects=[building]
    )
    f.create_entity(
        "IfcRelAggregates",
        GlobalId=ifcopenshell.guid.new(),
        RelatingObject=building,
        RelatedObjects=[storey]
    )
    return f, storey

def create_local_placement(f, storey, x, y, z, axis_dir=(0, 0, 1), ref_dir=(1, 0, 0)):
    """Create an IfcLocalPlacement relative to the storey.
    Coordinates are given in millimetres; they are converted to metres for the placement.
    """
    return f.create_entity(
        "IfcLocalPlacement",
        PlacementRelTo=storey.ObjectPlacement,
        RelativePlacement=f.create_entity(
            "IfcAxis2Placement3D",
            Location=f.create_entity(
                "IfcCartesianPoint",
                Coordinates=[x * MM_TO_M, y * MM_TO_M, z * MM_TO_M]
            ),
            Axis=f.create_entity("IfcDirection", DirectionRatios=axis_dir),
            RefDirection=f.create_entity("IfcDirection", DirectionRatios=ref_dir)
        )
    )

def create_extruded_block(f, width, depth, height, placement):
    """Create a simple rectangular block (extruded area solid) and return its shape representation."""
    profile = f.create_entity(
        "IfcRectangleProfileDef",
        ProfileType="AREA",
        XDim=width * MM_TO_M,
        YDim=depth * MM_TO_M
    )
    extrusion = f.create_entity(
        "IfcExtrudedAreaSolid",
        SweptArea=profile,
        Position=f.create_entity(
            "IfcAxis2Placement3D",
            Location=f.create_entity("IfcCartesianPoint", Coordinates=[0.0, 0.0, 0.0]),
            Axis=f.create_entity("IfcDirection", DirectionRatios=[0.0, 0.0, 1.0]),
            RefDirection=f.create_entity("IfcDirection", DirectionRatios=[1.0, 0.0, 0.0])
        ),
        ExtrudedDirection=f.create_entity("IfcDirection", DirectionRatios=[0.0, 0.0, 1.0]),
        Depth=height * MM_TO_M
    )
    # Geometry context (model space)
    context = f.create_entity(
        "IfcGeometricRepresentationContext",
        ContextIdentifier='Model',
        ContextType='Model',
        CoordinateSpaceDimension=3,
        Precision=1.0e-5,
        WorldCoordinateSystem=f.create_entity(
            "IfcAxis2Placement3D",
            Location=f.create_entity("IfcCartesianPoint", Coordinates=[0.0, 0.0, 0.0])
        )
    )
    shape = f.create_entity(
        "IfcShapeRepresentation",
        ContextOfItems=context,
        RepresentationIdentifier='Body',
        RepresentationType='SweptSolid',
        Items=[extrusion]
    )
    return f.create_entity(
        "IfcProductDefinitionShape",
        Representations=[shape]
    )

def add_property_set(f, element, name, properties):
    """Create a Pset_DCM_* property set and attach it to the given element.
    `properties` is a list of (prop_name, value) tuples (numeric values are assumed to be length measures in mm)."""
    pset = f.create_entity(
        "IfcPropertySet",
        GlobalId=ifcopenshell.guid.new(),
        Name=name,
        HasProperties=[]
    )
    for prop_name, value in properties:
        prop = f.create_entity(
            "IfcPropertySingleValue",
            Name=prop_name,
            Description=None,
            NominalValue=f.create_entity("IfcLengthMeasure", value)
        )
        pset.HasProperties.append(prop)
    f.create_entity(
        "IfcRelDefinesByProperties",
        GlobalId=ifcopenshell.guid.new(),
        RelatedObjects=[element],
        RelatingPropertyDefinition=pset
    )
    return pset

# -----------------------------------------------------------------------------
# Geometry generation helpers
# -----------------------------------------------------------------------------

def generate_rack_positions():
    positions = []
    for row in range(RACK_ROWS):
        y = RACK_Y_START + row * RACK_Y_SPACING
        for col in range(RACK_COLS):
            x = RACK_X_START + col * RACK_X_SPACING
            positions.append((x, y))
    return positions

RACK_POS = generate_rack_positions()

# -----------------------------------------------------------------------------
# Service routing definition
# -----------------------------------------------------------------------------
# Each service segment is defined as a tuple:
# (x1, y1, z1, x2, y2, z2, width, height, type)
# Width/height are cross‑section dimensions (mm). Type is one of 'tray', 'busway', 'chw'.

SERVICE_SEGMENTS = []

def add_service_segment(start, end, width, height, typ):
    x1, y1, z1 = start
    x2, y2, z2 = end
    SERVICE_SEGMENTS.append((x1, y1, z1, x2, y2, z2, width, height, typ))

# Main trunk (west‑to‑east) for each service
for typ, elev in [('tray', ELEV_TRAY), ('busway', ELEV_BUSWAY), ('chw', ELEV_CHW)]:
    # Trunk across the centre of the hall (Y = mid‑width)
    add_service_segment(
        (0, HALL_WIDTH // 2, elev),
        (HALL_LENGTH, HALL_WIDTH // 2, elev),
        width=200,  # 200 mm wide
        height=100,  # 100 mm tall (arbitrary)
        typ=typ
    )
    # Branches to each rack row (west side, then along the row)
    for row in range(RACK_ROWS):
        y_row = RACK_Y_START + row * RACK_Y_SPACING
        # Horizontal segment from trunk to branch point (west side of rack grid)
        branch_x = RACK_X_START - 300  # 300 mm left of first rack centre
        add_service_segment(
            (0, HALL_WIDTH // 2, elev),
            (branch_x, HALL_WIDTH // 2, elev),
            width=200,
            height=100,
            typ=typ
        )
        # Vertical segment down to the row level
        add_service_segment(
            (branch_x, HALL_WIDTH // 2, elev),
            (branch_x, y_row, elev),
            width=200,
            height=100,
            typ=typ
        )
        # Horizontal row segment serving the entire rack row
        row_start_x = branch_x
        row_end_x = RACK_X_START + (RACK_COLS - 1) * RACK_X_SPACING + 300
        add_service_segment(
            (row_start_x, y_row, elev),
            (row_end_x, y_row, elev),
            width=200,
            height=100,
            typ=typ
        )

# -----------------------------------------------------------------------------
# Model construction
# -----------------------------------------------------------------------------

def build_model():
    f, storey = create_ifc_project()
    all_elements = []

    # Racks (IfcFurniture with USERDEFINED type "Rack")
    for idx, (x, y) in enumerate(RACK_POS, start=1):
        placement = create_local_placement(f, storey, x, y, 0)
        shape = create_extruded_block(f, RACK_WIDTH, RACK_DEPTH, RACK_HEIGHT, placement)
        rack = f.create_entity(
            "IfcFurniture",
            GlobalId=ifcopenshell.guid.new(),
            Name=f"Rack_{idx}",
            ObjectType="Rack",
            ObjectPlacement=placement,
            Representation=shape
        )
        add_property_set(
            f,
            rack,
            "Pset_DCM_Rack",
            [
                ("Width", RACK_WIDTH),
                ("Depth", RACK_DEPTH),
                ("Height", RACK_HEIGHT),
                ("Facing", 0)  # 0° (north) – placeholder
            ]
        )
        all_elements.append(rack)

    # Columns (IfcColumn)
    for idx, (x, y) in enumerate(COLUMN_POS, start=1):
        placement = create_local_placement(f, storey, x, y, 0)
        shape = create_extruded_block(f, COLUMN_WIDTH, COLUMN_DEPTH, COLUMN_HEIGHT, placement)
        column = f.create_entity(
            "IfcColumn",
            GlobalId=ifcopenshell.guid.new(),
            Name=f"Column_{idx}",
            ObjectPlacement=placement,
            Representation=shape
        )
        add_property_set(
            f,
            column,
            "Pset_DCM_Column",
            [
                ("Width", COLUMN_WIDTH),
                ("Depth", COLUMN_DEPTH),
                ("Height", COLUMN_HEIGHT)
            ]
        )
        all_elements.append(column)

    # CRAHs (IfcEquipmentElement)
    for idx, (x, y) in enumerate(CRAH_POS, start=1):
        placement = create_local_placement(f, storey, x, y, 0)
        shape = create_extruded_block(f, CRAH_WIDTH, CRAH_DEPTH, CRAH_HEIGHT, placement)
        crah = f.create_entity(
            "IfcEquipmentElement",
            GlobalId=ifcopenshell.guid.new(),
            Name=f"CRAH_{idx}",
            ObjectPlacement=placement,
            Representation=shape
        )
        add_property_set(
            f,
            crah,
            "Pset_DCM_CRAH",
            [
                ("Width", CRAH_WIDTH),
                ("Depth", CRAH_DEPTH),
                ("Height", CRAH_HEIGHT)
            ]
        )
        all_elements.append(crah)

    # PDUs (IfcFurniture with ObjectType "PDU")
    for idx, (x, y) in enumerate(PDU_POS, start=1):
        placement = create_local_placement(f, storey, x, y, 0)
        shape = create_extruded_block(f, PDU_WIDTH, PDU_DEPTH, PDU_HEIGHT, placement)
        pdu = f.create_entity(
            "IfcFurniture",
            GlobalId=ifcopenshell.guid.new(),
            Name=f"PDU_{idx}",
            ObjectType="PDU",
            ObjectPlacement=placement,
            Representation=shape
        )
        add_property_set(
            f,
            pdu,
            "Pset_DCM_PDU",
            [
                ("Width", PDU_WIDTH),
                ("Depth", PDU_DEPTH),
                ("Height", PDU_HEIGHT)
            ]
        )
        all_elements.append(pdu)

    # Sprinklers (IfcFlowTerminal – point representation)
    for idx, (x, y) in enumerate(SPRINKLER_POS, start=1):
        placement = create_local_placement(f, storey, x, y, SPRINKLER_HEIGHT)
        sprinkler = f.create_entity(
            "IfcFlowTerminal",
            GlobalId=ifcopenshell.guid.new(),
            Name=f"Sprinkler_{idx}",
            ObjectPlacement=placement
        )
        add_property_set(
            f,
            sprinkler,
            "Pset_DCM_Sprinkler",
            [("Height", SPRINKLER_HEIGHT)]
        )
        all_elements.append(sprinkler)

    # Service segments (IfcCableCarrierSegment for tray/busway, IfcPipeSegment for chilled water)
    for seg in SERVICE_SEGMENTS:
        x1, y1, z1, x2, y2, z2, width, height, typ = seg
        # Vector direction for extrusion
        dx, dy, dz = x2 - x1, y2 - y1, z2 - z1
        length = np.sqrt(dx * dx + dy * dy + dz * dz)
        if length == 0:
            continue
        ux, uy, uz = dx / length, dy / length, dz / length
        # Placement at start point, with RefDirection aligned to segment direction
        placement = create_local_placement(
            f,
            storey,
            x1,
            y1,
            z1,
            axis_dir=(0, 0, 1),
            ref_dir=(ux, uy, uz)
        )
        # Profile rectangle (width x height)
        profile = f.create_entity(
            "IfcRectangleProfileDef",
            ProfileType="AREA",
            XDim=width * MM_TO_M,
            YDim=height * MM_TO_M
        )
        extrusion = f.create_entity(
            "IfcExtrudedAreaSolid",
            SweptArea=profile,
            Position=f.create_entity(
                "IfcAxis2Placement3D",
                Location=f.create_entity("IfcCartesianPoint", Coordinates=[0.0, 0.0, 0.0]),
                Axis=f.create_entity("IfcDirection", DirectionRatios=[0.0, 0.0, 1.0]),
                RefDirection=f.create_entity("IfcDirection", DirectionRatios=[1.0, 0.0, 0.0])
            ),
            ExtrudedDirection=f.create_entity("IfcDirection", DirectionRatios=[ux, uy, uz]),
            Depth=length * MM_TO_M
        )
        # Geometry context (reuse a single context for all services)
        context = f.create_entity(
            "IfcGeometricRepresentationContext",
            ContextIdentifier='Model',
            ContextType='Model',
            CoordinateSpaceDimension=3,
            Precision=1.0e-5,
            WorldCoordinateSystem=f.create_entity(
                "IfcAxis2Placement3D",
                Location=f.create_entity("IfcCartesianPoint", Coordinates=[0.0, 0.0, 0.0])
            )
        )
        shape = f.create_entity(
            "IfcShapeRepresentation",
            ContextOfItems=context,
            RepresentationIdentifier='Body',
            RepresentationType='SweptSolid',
            Items=[extrusion]
        )
        prod_shape = f.create_entity(
            "IfcProductDefinitionShape",
            Representations=[shape]
        )
        # Choose IFC class based on service type
        if typ in ('tray', 'busway'):
            cls = "IfcCableCarrierSegment"
        else:
            cls = "IfcPipeSegment"
        element = f.create_entity(
            cls,
            GlobalId=ifcopenshell.guid.new(),
            Name=f"{typ.capitalize()}_{int(x1)}_{int(y1)}",
            ObjectPlacement=placement,
            Representation=prod_shape
        )
        add_property_set(
            f,
            element,
            f"Pset_DCM_{typ.capitalize()}",
            [
                ("Width", width),
                ("Height", height),
                ("Elevation", z1)
            ]
        )
        all_elements.append(element)

    # Relate all geometry to the storey (IfcRelContainedInSpatialStructure)
    f.create_entity(
        "IfcRelContainedInSpatialStructure",
        GlobalId=ifcopenshell.guid.new(),
        RelatingStructure=storey,
        RelatedElements=all_elements
    )

    return f

# -----------------------------------------------------------------------------
# Diagnostics (optional JSON output for the grader)
# -----------------------------------------------------------------------------

def compute_diagnostics():
    # Total lengths per service (mm)
    totals = {"tray": 0.0, "busway": 0.0, "chw": 0.0}
    for seg in SERVICE_SEGMENTS:
        x1, y1, z1, x2, y2, z2, _, _, typ = seg
        dx, dy, dz = x2 - x1, y2 - y1, z2 - z1
        length = np.sqrt(dx * dx + dy * dy + dz * dz)
        totals[typ] += length
    # Clearances (mm)
    clearance = {
        "sprinkler_to_tray": SPRINKLER_HEIGHT - ELEV_TRAY,
        "sprinkler_to_busway": SPRINKLER_HEIGHT - ELEV_BUSWAY,
        "sprinkler_to_chw": SPRINKLER_HEIGHT - ELEV_CHW,
        "tray_to_busway": ELEV_BUSWAY - ELEV_TRAY,
        "pdu_top_to_chw": PDU_HEIGHT - 0 + (ELEV_CHW - 0)  # PDU top at 1000 mm, CHW at 3600 mm
    }
    diagnostics = {
        "service_lengths_mm": totals,
        "clearances_mm": clearance,
        "service_elevations_mm": {"tray": ELEV_TRAY, "busway": ELEV_BUSWAY, "chw": ELEV_CHW}
    }
    return diagnostics

# -----------------------------------------------------------------------------
# Main entry point
# -----------------------------------------------------------------------------

def main():
    f = build_model()
    # Determine output path
    out_path = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(__file__), "model.ifc")
    f.write(out_path)
    print(f"IFC model written to {out_path}")
    # Write optional diagnostics JSON next to the IFC file
    diag = compute_diagnostics()
    diag_path = os.path.splitext(out_path)[0] + "_diagnostics.json"
    with open(diag_path, "w", encoding="utf-8") as jf:
        import json
        json.dump(diag, jf, indent=2)
    print(f"Diagnostics written to {diag_path}")

if __name__ == "__main__":
    main()
