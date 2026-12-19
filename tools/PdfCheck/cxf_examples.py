"""Synthetic CxF data for output intents. Each patch has a generated spectrum."""
from xml.etree import ElementTree as ET

CORE = "http://colorexchangeformat.com/CxF3-core"
INK = "http://colorexchangeformat.com/CxF3-SpotInkCharacterisation"
DATE = "2026-03-15T12:15:00Z"


def child(parent, name, value=None, **attributes):
    node = ET.SubElement(parent, "cx:" + name, attributes)
    node.text = value
    return node


def series(parent, ident, illumination):
    spec = child(child(parent, "ColorSpecification", Id=ident), "MeasurementSpec")
    child(spec, "MeasurementType", "Spectrum_Reflectance")
    geometry = child(child(spec, "GeometryChoice"), "SingleAngle")
    child(geometry, "SingleAngleConfiguration", "Annular")
    child(geometry, "IlluminationAngle", "45")
    child(geometry, "MeasurementAngle", "0")
    child(spec, "WavelengthRange", StartWL="380", Increment="10")
    child(spec, "Aperture", "3 mm")
    child(spec, "Backing", "White")
    child(child(spec, "Device"), "DeviceIllumination", illumination)


def cxf(names=("Red",), *, tints=(0, 50, 100), black=True, separate=False, second=None):
    root = ET.Element("cx:CxF", {"xmlns:cx": CORE, "xmlns:s": INK})
    info = child(root, "FileInformation")
    child(info, "Creator", "FreeSlate")
    child(info, "CreationDate", DATE)
    child(info, "Description", "Ink trials")
    resources = child(root, "Resources")
    objects = child(resources, "ObjectCollection")
    conditions = child(resources, "ColorSpecificationCollection")
    series(conditions, "Day", "M1_Daylight")
    if second:
        series(conditions, "Alt", second)
    custom = child(root, "CustomResources")
    for pos, name in enumerate(names):
        ink = ET.SubElement(custom, "s:SpotInkCharacterisation", SpotInkName=name, SubstrateName="Proof",
                            SubstrateType="Paper", PrintProcess="InkJet")
        substrate = ET.SubElement(ink, "s:MeasurementSet", Background="Substrate")
        if black:
            overprint = ET.SubElement(ink, "s:MeasurementSet", Background="Process_Black")
        for idx, tint in enumerate(tints):
            for dark in range(1 + int(black)):
                key = f"A{pos}_{idx}"
                if separate and dark:
                    key += "_B"
                if separate or not dark:
                    obj = child(objects, "Object", Id=key, ObjectType="Standard", Name=key)
                    child(obj, "CreationDate", DATE)
                    values = child(obj, "ColorValues")
                measurement = ET.SubElement(overprint if dark else substrate, "s:Measurement",
                                            ObjectRef=key, TintLevel=str(tint))
                samples = (0.06 + i * 0.002 + (0.02 if dark else 0.8) * (1 - 0.01 * tint) for i in range(36))
                curve = child(values, "ReflectanceSpectrum", " ".join(f"{n:.3f}" for n in samples),
                              ColorSpecification="Alt" if second and dark else "Day")
                if dark and not separate:
                    curve.set("Name", "Over")
                    measurement.set("ReflectanceSpectrumNameRef", "Over")
    return ET.tostring(root, encoding="utf-8")
