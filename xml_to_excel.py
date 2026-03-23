import xml.etree.ElementTree as ET
import pandas as pd
from pathlib import Path

NS = {"dte": "http://www.sat.gob.gt/dte/fel/0.2.0"}


def get(el, path, default=""):
    found = el.find(path, NS)
    if found is None:
        return default
    return (found.text or "").strip()


def attr(el, name, default=""):
    return el.get(name, default)


def process_xmls(xml_dir: Path) -> pd.DataFrame:
    records = []
    errors = []

    for xml_path in sorted(Path(xml_dir).glob("*.xml")):
        try:
            tree = ET.parse(xml_path)
            root = tree.getroot()

            emision = root.find(".//dte:DatosEmision", NS)
            if emision is None:
                continue

            # Header
            gen = emision.find("dte:DatosGenerales", NS)
            fecha = attr(gen, "FechaHoraEmision")
            moneda = attr(gen, "CodigoMoneda")

            emisor = emision.find("dte:Emisor", NS)
            nit_emisor = attr(emisor, "NITEmisor")
            nombre_emisor = attr(emisor, "NombreEmisor")

            receptor = emision.find("dte:Receptor", NS)
            id_receptor = attr(receptor, "IDReceptor")
            nombre_receptor = attr(receptor, "NombreReceptor")

            totales = emision.find("dte:Totales", NS)
            gran_total = get(totales, "dte:GranTotal")
            impuesto_total_el = totales.find(".//dte:TotalImpuesto", NS)
            total_iva = (
                attr(impuesto_total_el, "TotalMontoImpuesto")
                if impuesto_total_el is not None
                else ""
            )

            cert = root.find(".//dte:Certificacion", NS)
            num_auth_el = (
                cert.find("dte:NumeroAutorizacion", NS) if cert is not None else None
            )
            num_autorizacion = (
                (num_auth_el.text or "").strip()
                if num_auth_el is not None
                else xml_path.stem
            )

            # Line items
            items = emision.findall(".//dte:Item", NS)
            for item in items:
                impuesto = item.find(".//dte:Impuesto", NS)
                monto_gravable = (
                    get(impuesto, "dte:MontoGravable") if impuesto is not None else ""
                )
                monto_impuesto = (
                    get(impuesto, "dte:MontoImpuesto") if impuesto is not None else ""
                )

                records.append(
                    {
                        "Archivo": xml_path.name,
                        "NumeroAutorizacion": num_autorizacion,
                        "FechaHoraEmision": fecha,
                        "Moneda": moneda,
                        "NITEmisor": nit_emisor,
                        "NombreEmisor": nombre_emisor,
                        "IDReceptor": id_receptor,
                        "NombreReceptor": nombre_receptor,
                        "NumeroLinea": attr(item, "NumeroLinea"),
                        "BienOServicio": attr(item, "BienOServicio"),
                        "Cantidad": get(item, "dte:Cantidad"),
                        "Descripcion": get(item, "dte:Descripcion"),
                        "PrecioUnitario": get(item, "dte:PrecioUnitario"),
                        "Precio": get(item, "dte:Precio"),
                        "Descuento": get(item, "dte:Descuento"),
                        "OtrosDescuento": get(item, "dte:OtrosDescuento"),
                        "MontoGravable": monto_gravable,
                        "MontoImpuesto": monto_impuesto,
                        "Total": get(item, "dte:Total"),
                        "GranTotal": gran_total,
                        "TotalIVA": total_iva,
                    }
                )

        except Exception as e:
            errors.append((xml_path.name, str(e)))

    df = pd.DataFrame(records)
    if not df.empty:
        df = df.convert_dtypes()
    return df, errors


if __name__ == "__main__":
    df, errors = process_xmls(Path("./xmls/el-nuevo"))
    for name, err in errors:
        print(f"Error processing {name}: {err}")
    df.to_excel("output_xml.xlsx", index=False, engine="openpyxl")
    print(
        f"Done — {len(df)} line items from {df['Archivo'].nunique()} invoices written to output_xml.xlsx."
    )
