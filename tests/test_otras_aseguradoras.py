import io
import sys
from pathlib import Path

import openpyxl
import pandas as pd

BASE_DIR = Path(__file__).resolve().parent.parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

from cartera_processor import read_uploaded_file
from excel_exporter import export_cartera_to_excel
from otras_aseguradoras import (
    OTRAS_ASEGURADORAS_COLUMNS,
    OTRAS_ASEGURADORAS_SHEET,
    process_otras_aseguradoras,
)


class _DummyUpload:
    def __init__(self, name: str, text: str):
        self.name = name
        self._bytes = text.encode("utf-8")

    def getvalue(self) -> bytes:
        return self._bytes


CSV_CREDITO = (
    "\xa0Nro Referencia\xa0,\xa0Nro. Crédito\xa0,\xa0Nombre del Tomador\xa0,Cedula,Poliza,,"
    "\xa0Fecha de Otorgamiento\xa0,\xa0Fecha de Cancelación\xa0,\xa0Estado\xa0,\xa0Valor del Crédito\xa0,\xa0Saldo del Crédito\xa0,,\n"
    '0100000152435739\xa0,1524357\xa0,ARIZA CHAVARRIA JHONATAN ESTEB\xa0,98717171\xa0,1018000089701\xa0,'
    'Se llam en dos ocaciones y se envia saludito,05-OCT-26\xa0,05-AUG-27\xa0,VIGENTE\xa0,"$3,657,418.00\xa0","$3,311,791.00\xa0",(316) 5276452,ES\n'
    '0100000147943034\xa0,1479430\xa0,ECHAVARRIA ESPAÑA SAS\xa0,,,,25-MAY-26\xa0,25-MAR-27\xa0,VIGENTE\xa0,"$5,727,943.00\xa0","$1,770,793.00\xa0",,\n'
)

CSV_HDI = (
    "Clave,Sucursal,Producto (SBU),Agrupación Ramo,Ramo,Placa,Número de Póliza,Número de Certificado,"
    "Documento / Suplemento,Número del Recibo,Edad de la Cartera,Fecha de Inicio de Vigencia,Fecha Fin de Vigencia,"
    "Fecha de Expedición,Tipo de Coasegurado / Coaseguro,% Participación Coaseguro,Tipo de Identificación,"
    "Número Identificación Cliente,Tomador,Ciudad del Cliente,Valor Prima Neta,Valor Impuestos IVA,"
    "Valor Impuestos Runt,Valor Gatos de Expedición,Valor Total,Fecha de Generación,días mora\n"
    '"95,318",18,Autos,TOTAL AUTO HDI,6031,NFY790,"94,482,553",0,0,"104,333,634",-16,2026-12-19,2027-12-19,'
    '2026-11-23,N,0,C,42866555,JARAMILLO MEJIA GLORIA CECILIA,MEDELLIN,"1,224,219","233,717",0,"5,877","1,463,813",2026-12-03,0\n'
    '"95,318",18,Autos,TOTAL AUTO HDI,6031,HGW482,"524,548",0,1,"103,594,891",24,2026-11-09,2027-11-09,'
    '2026-11-06,N,0,C,1000416824,DURAN TAMI JUAN GUILLERMO,MEDELLIN,"2,064,538","393,380",0,"5,877","2,463,795",2026-12-03,24\n'
)

CSV_FINESA = (
    "No.CREDITO,No.IDENTIFICACION,NOMBRE CLIENTE,DIA DE PAGO CUOTA,CUOTAS,DICIEMBRE 2026,NOVIEMBRE 2026,"
    "OCTUBRE 2026,DIAS MORA,No.POLIZA,PLACA,ASEGURADORA,EST CARTERA,FECHA REVOCACION\n"
    "203139202,43558659,ECHEVERRI CUARTAS MARIA ISABEL,28,003/010,374142,374752,0,3,'024150282',NIK786,ALLIANZ,NORMAL,\n"
    "203096425,1037571496,RODRIGUEZ GIL PAOLA CAROLINA,31,004/012,0,77247,0,0,'200000534',KBR179,QUALITAS COMPANIA DE SEGUROS COLOMBIA SA,NORMAL,\n"
)

CSV_SBS = (
    "codigo_agente,nombre_agente,email_agente,idpv,identificacion,nombre_asegurado,numero_poliza,endoso,"
    "codigo_ramo,ramo,fecha_emision,fecha_desde,fecha_hasta,saldo_neto,antiguedad_cartera,dias_antiguedad,"
    "consecutivo_factura,fecha_emision,correo_factura\n"
    '202299,GUIABIEN,escribenos@guiabien.com,16560424,39443387,GIRARD VILLA ANA MARGARITA,1013878,0,251,'
    'PÃ\x93LIZA HOGAREÃ\x91A,2026-11-03,2026-10-29,2027-10-29,989611.81,Entre 0 y 30,27,FP2023842,2026-11-03,"feclientes@sbseguros.co"\n'
)

CSV_ESTADO = (
    "SUCURSAL,RAMO,POLIZA,CERTIFICADO,factura_electronica,txt_aseg,NIT_TOMADOR,TOMADOR,COD_INTERMEDIARIO,"
    "INTERMEDIARIO,Tipo Cobro,FEC_VIG_DESDE,FEC_VIG_HASTA,FEC_EMISION,DIAS_DE_EMISION,ANTIGUEDAD_EMISION,"
    "PRIMA_TOTAL,RESPONSABLE_CARTERA,ESTADO\n"
    "MEDELLIN,AUTOMOVILES,2000511971,1804200656,031F-2781856,ROLDAN ROLDAN KEVIN OSWALDO,1017207501,"
    "KEVIN OSWALDO ROLDAN,80002467,GUIABIEN,MENSUAL,2025-03-13,2025-04-13,2025-03-13,613,Mayor de 360,515750,CAMILO CUERVO,MOROSA\n"
)

CSV_ALLIANZ = (
    "Cliente - Tomador,Póliza,MATRICULA,F.INI VIG,F.FIN VIG,Nombre Macroramo,Número Ramo,Recibo,"
    "Nombre Sucursal,Regional,Nombre Asesor,Aplicación,Comisión,1-30,31-90,91-180,180+,Vencida,No Vencida,"
    "F. Límite Pago,Comisión Vencida,Proporción Vencida,Cartera Total\n"
    'CONTREEBUTE SAS                              ,23816532,          ,2026-11-01,2026-12-01,Salud,205,367511791,'
    'Medellin 2,Antioquia ,GUIABIEN ASESORES EN SEGUROS LTDA_1707968,0,99678.99,0,0,0,0,0,615664,2026-12-01,0,0,615664\n'
    '"ZULUAGA ARAQUE, DANIELA                      ",23897006,LTQ372    ,2026-11-06,2026-12-06,Automóviles,1243,368927129,'
    'Medellin 2,Antioquia ,GUIABIEN ASESORES EN SEGUROS LTDA_1707968,0,41582.38,0,0,0,0,0,395864,2026-12-06,0,0,395864\n'
)


def test_all_six_insurer_formats_homologation_and_export():
    uploads = [
        ("bolivar_credito.csv", read_uploaded_file(_DummyUpload("bolivar_credito.csv", CSV_CREDITO))),
        ("cartera_hdi.csv", read_uploaded_file(_DummyUpload("cartera_hdi.csv", CSV_HDI))),
        ("finesa_financiacion.csv", read_uploaded_file(_DummyUpload("finesa_financiacion.csv", CSV_FINESA))),
        ("sbs_cartera.csv", read_uploaded_file(_DummyUpload("sbs_cartera.csv", CSV_SBS))),
        ("seguros_del_estado.csv", read_uploaded_file(_DummyUpload("seguros_del_estado.csv", CSV_ESTADO))),
        ("allianz_cartera.csv", read_uploaded_file(_DummyUpload("allianz_cartera.csv", CSV_ALLIANZ))),
    ]

    asesores_map = {
        "524548": "Asesor_HDI",
        "024150282": "Asesor_Allianz_Finesa",
        "23816532": "Asesor_Allianz",
    }
    no_contactar_set = {"39443387"}  # SBS client

    ref_date = pd.Timestamp("2026-12-03")
    df_out, summaries = process_otras_aseguradoras(
        uploads,
        asesores_map=asesores_map,
        no_contactar_set=no_contactar_set,
        reference_date=ref_date,
    )

    assert list(df_out.columns) == OTRAS_ASEGURADORAS_COLUMNS
    assert len(df_out) == 10
    assert {s["formato"] for s in summaries} == {
        "credito_financiacion",
        "hdi",
        "finesa_multi",
        "sbs",
        "estado_emision",
        "allianz",
    }

    # Verificar orden descendente por Días Cartera (613 primero, luego 27, 24, 3, 2, 0, 0, -3, y NaN al final)
    dias_non_null = df_out["Días Cartera"].dropna().tolist()
    assert dias_non_null == sorted(dias_non_null, reverse=True)
    assert dias_non_null[0] == 613
    assert dias_non_null[-1] == -3
    assert pd.isna(df_out.iloc[-1]["Días Cartera"])
    assert pd.isna(df_out.iloc[-2]["Días Cartera"])

    # Verificar homologación por formato
    row_estado = df_out[df_out["Póliza"] == "2000511971"].iloc[0]
    assert row_estado["Aseguradora"] == "Seguros del Estado"
    assert row_estado["Saldo a pagar"] == 515750.0

    row_sbs = df_out[df_out["Póliza"] == "1013878"].iloc[0]
    assert row_sbs["Aseguradora"] == "SBS Seguros"
    assert row_sbs["Solución"] == "PÓLIZA HOGAREÑA"  # Mojibake corregido
    assert row_sbs["Estado_Contacto"] == "No contactar"

    row_hdi = df_out[df_out["Póliza"] == "524548"].iloc[0]
    assert row_hdi["Aseguradora"] == "HDI Seguros"
    assert row_hdi["Asesor principal"] == "Asesor_HDI"
    assert row_hdi["Saldo a pagar"] == 2463795.0

    row_finesa = df_out[df_out["Póliza"] == "024150282"].iloc[0]
    assert row_finesa["Aseguradora"] == "ALLIANZ"
    assert row_finesa["Saldo a pagar"] == 374142.0 + 374752.0
    assert row_finesa["Asesor principal"] == "Asesor_Allianz_Finesa"

    row_allianz = df_out[df_out["Póliza"] == "23816532"].iloc[0]
    assert row_allianz["Aseguradora"] == "Allianz"
    assert row_allianz["Días Cartera"] == 2  # 2026-12-03 - 2026-12-01
    assert row_allianz["Asesor principal"] == "Asesor_Allianz"

    row_cred = df_out[df_out["Póliza"] == "1018000089701"].iloc[0]
    assert row_cred["Teléfono"] == "(316) 5276452"
    assert "saludito" in row_cred["Observaciones"]
    assert row_cred["Saldo a pagar"] == 3311791.0

    # Verificar exportación a Excel con la hoja 'Otras aseguradoras', autofiltro y formatos numéricos
    excel_bytes = export_cartera_to_excel({OTRAS_ASEGURADORAS_SHEET: df_out})
    wb = openpyxl.load_workbook(io.BytesIO(excel_bytes))
    assert OTRAS_ASEGURADORAS_SHEET in wb.sheetnames
    ws = wb[OTRAS_ASEGURADORAS_SHEET]
    assert ws.auto_filter.ref is not None
    assert ws.max_row == len(df_out) + 1
    # Columna H (8) es Saldo a pagar, fila 2 debe ser numérico
    assert isinstance(ws.cell(row=2, column=8).value, (int, float))
    assert ws.cell(row=2, column=8).number_format == "$ #,##0"
    print("[PASS] test_all_six_insurer_formats_homologation_and_export passed")


if __name__ == "__main__":
    test_all_six_insurer_formats_homologation_and_export()
    print("\nALL OTRAS ASEGURADORAS TESTS PASSED SUCCESSFULLY!")
