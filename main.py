import pandas, re, json, math
import streamlit as st
from typing import Dict, Any, Optional, Union, List
from pandas import DataFrame


class Datos():

    def __init__(self):

        # INFORMACION
        self.DATAFRAME = None # <- Aqui está toda la informacion del EXCEL
        self.JSON_INICIAL: Optional[Dict[str, Any]] = None # <- AQUI ESTA TODA LA INFORMACION DEL JSON.

        # DATOS
        psi =  """Son datos de un solo uso. Se consiguen una vez y no cambian."""

        self.FECHAS_UNICAS = None
        self.CONJUNTOS_PRODUCTOS = None
        self.FECHA_INICIO = None
        self.FECHA_FIN = None
        self.NUMERO_PERMISO = None
        self.TIPO_REPORTE = 1

        # DATOS POR FILA 
        psi = """Producto de la funcion 'set_datos_fila()'.
            Representan los valores por separado de una fila del df.
            se utilizan para evaluar condiciones en tiempo de ejecucion
            dentro de un 'for' al df.
            Estos cambian todo el tiempo, pero así es como debe de ser.
        """
        self.DIA_A_REPORTAR = None
        self.INVENTARIO = None
        self.PRODUCTO_ID = None
        self.SUBPRODUCTO_ID = None
        self.FLETE_PERMISIONARIO_VENTA = None
        self.NUMERO_PERMISO_CRE_CLIENTE = None
        self.PRECIO_VENTA = None
        self.VOLUMEN_VENDIDO = None
        self.ENTIDAD = False
        self.MUNICIPIO = False
        self.COSTO_FLETE = None
        self.PERMISO_TRANSPORTISTA = None
        self.VALUE_FLETE = None
        self.PRECIO_DESCUENTO_INCLUIDO = None
        self.OTRO_TIPO_DESCUENTO = None
        self.TIPO_DESCUENTO_ID = None
        self.VALUE_DESCUENTO = None
        self.PRECIO_COMPRA = None
        self.VOLUMEN_COMPRADO = None
        self.NUMERO_PERMISO_CRE_PROVEEDOR = None

        # NOMBRES ATRIBUTOS.
        psi = """Nombres agrupados para los atributos del json resultante."""

        self.ATRIB_PERMISO = "Permiso"
        self.ATRIB_FECHA = "Fecha"
        self.ATRIB_NUMERO = "Numero"
        self.ATRIB_FECHA_INICIO = "FechaInicio"
        self.ATRIB_FECHA_FIN = "FechaFin"
        self.ATRIB_TIPO_REPORTE = "TipoReporte"
        self.ATRIB_PRODUCTO = "Producto"
        self.ATRIB_DIA_A_REPORTAR = "Diaareportar"
        self.ATRIB_INVENTARIO = "Inventario"
        self.ATRIB_VENTAS_NACIONAL = "VentasNacional"
        self.ATRIB_EXPORTACION = "Exportacion"
        self.ATRIB_COMPRAS_NACIONAL = "ComprasNacional"
        self.ATRIB_IMPORTACION = "Importacion"
        self.ATRIB_PRODUCTO_ID = "ProductoId"
        self.ATRIB_SUBPRODUCTO_ID = "SubProductoId"
        self.ATRIB_USUARIO_FINAL = "UsuarioFinal"
        self.ATRIB_PERMISIONARIO_CRE_CLIENTE = "PermisionarioCRECliente"
        self.ATRIB_FLETE_PERMISIONARIO_VENTA = "FleteVNPermisionarioCRE"
        self.ATRIB_NUMERO_PERMISO_CRE_CLIENTE = "NumeroPermisoCRECliente"
        self.ATRIB_PRECIO_VENTA = "PrecioVenta"
        self.ATRIB_VOLUMEN_VENDIDO = "VolumenVendido"
        self.ATRIB_ENTIDAD = "EntidadSpecified"
        self.ATRIB_MUNICIPIO = "MunicipioSpecified"
        self.ATRIB_REFINERIA = "Refineria"
        self.ATRIB_PERMISIONARIO_CRE_PROVEEDOR = "PermisionarioCREProveedor"
        self.ATRIB_FLETE_PERMISIONARIO_COMPRA = "FleteCompraNacionalPermisionarioCRE"
        self.ATRIB_COSTO_FLETE = "CostoFlete"
        self.ATRIB_PERMISO_TRANSPORTISTA = "PermisoTransportista"
        self.ATRIB_VALUE_FLETE = "Value"
        self.ATRIB_DESCUENTO_PERMISIONARIO_COMPRA = "DescuentoCompraNacionalPermisionarioCRE"
        self.ATRIB_PRECIO_DESCUENTO_INCLUIDO = "PrecioDescuentoIncluido"
        self.ATRIB_OTRO_TIPO_DESCUENTO = "OtroTipoDescuento"
        self.ATRIB_TIPO_DESCUENTO_ID = "TipoDescuentoId"
        self.ATRIB_VALUE_DESCUENTO = "Value"
        self.ATRIB_PRECIO_COMPRA = "PrecioCompra"
        self.ATRIB_VOLUMEN_COMPRADO = "VolumenComprado"
        self.ATRIB_NUMERO_PERMISO_CRE_PROVEEDOR = "NumeroPermisoCREProveedor"

        # HEAD
        psi =  """Nombres que deben tener las columnas del excel leido."""

        self.HEAD_DIA_A_REPORTAR = "Diaareportar"
        self.HEAD_TIPO_MOVIMIENTO = "TipoMov"
        self.HEAD_COSTO_FLETE = "CostoFlete"
        self.HEAD_NUMERO_PERMISO_CRE_CLIENTE = "NumeroPermisoCRECliente"
        self.HEAD_PRECIO_VENTA = "PrecioVenta"
        self.HEAD_VOLUMEN_VENDIDO = "VolumenVendido"
        self.HEAD_ENTIDAD = "Entidad"
        self.HEAD_MUNICIPIO = "Municipio"
        self.HEAD_PRODUCTO = "ProductoId"
        self.HEAD_SUBPRODUCTO = "SubProductoId"
        self.HEAD_PRECIO_DESCUENTO_INCLUIDO = "PrecioDescuentoIncluido"
        self.HEAD_PERMISO_TRANSPORTISTA = "PermisoTransportista"
        self.HEAD_PRECIO_COMPRA = "PrecioCompra"
        self.HEAD_VOLUMEN_COMPRADO = "VolumenComprado"
        self.HEAD_NUMERO_PERMISO_CRE_PROVEEDOR = "NumeroPermisoCREProveedor"
        self.HEAD_TIPO_DESCUENTO_ID = "TipoDescuentoId"

        self.lista_de_nombres_columnas = [
            self.HEAD_DIA_A_REPORTAR, self.HEAD_TIPO_MOVIMIENTO, self.HEAD_COSTO_FLETE,
            self.HEAD_NUMERO_PERMISO_CRE_CLIENTE, self.HEAD_PRECIO_VENTA, self.HEAD_VOLUMEN_VENDIDO,
            self.HEAD_ENTIDAD, self.HEAD_MUNICIPIO, self.HEAD_PRODUCTO, self.HEAD_SUBPRODUCTO, 
            self.HEAD_PRECIO_DESCUENTO_INCLUIDO, self.HEAD_PERMISO_TRANSPORTISTA, self.HEAD_PRECIO_COMPRA,
            self.HEAD_VOLUMEN_COMPRADO, self.HEAD_NUMERO_PERMISO_CRE_PROVEEDOR, self.HEAD_TIPO_DESCUENTO_ID
        ]

        


    def set_dataframe(self, archivo: DataFrame):
        """Establece el df con el que se va a trabajar durante
            la ejecucion del programa.
        """
        try:
            self.DATAFRAME = pandas.read_excel(archivo, sheet_name=0)
            if self.DATAFRAME.empty:
                raise ValueError("El DataFrame está vacío")
            
            self.validar_columnas()

        except Exception as e:
            print(
                "ERROR - Ocurrió un error al establecer el DataFrame.\n"
                f"Descripción:\n{e}"
            )
            raise  # ← vuelve a lanzar el error original



    def set_fechas_unicas(self) -> list:
        """Obtiene una lista con las fechas unicas del dataframe.
            Ejemplo: '2025-12-19 00:00:00', '2025-12-20 00:00:00'
        """
        dataframe = self.DATAFRAME
        dataframe[self.ATRIB_DIA_A_REPORTAR] = dataframe[self.ATRIB_DIA_A_REPORTAR].dt.normalize()
        self.FECHAS_UNICAS = [e.strftime('%Y-%m-%dT%H:%M:%S') for e in sorted(dataframe[self.ATRIB_DIA_A_REPORTAR].dropna().unique())]
        self.validar_FECHAS_UNICAS()

    def validar_FECHAS_UNICAS(self):
        """Valida que solo se incluya un rango de 7 dias en el df.
            Esto por que el json a reportar es de 1 semana. 
        """
        fechas = self.FECHAS_UNICAS
        valor = len(fechas)
        if valor > 7:
            raise IndexError(f"El documento contiene {valor - 7} fecha mas de los que deberia. \nFechas encontradas: {fechas}")
        
        
    def validar_columnas(self):
        columnas = self.DATAFRAME.columns
        no_encontrados = []

        for encabezado in self.lista_de_nombres_columnas:
            if encabezado not in columnas:
                no_encontrados.append(encabezado)

        if len(no_encontrados) > 0:
            raise RuntimeError(
                "El excel no contiene las siguientes columnas requeridas, revise los nombres de las columnas en su archivo.",
                f"{no_encontrados}"
                )
                
        

    def set_fechainicio_fechafin(self):
        "Obtiene la fecha de inicio y la fecha de fin."
        fechas = self.FECHAS_UNICAS
        self.FECHA_INICIO = fechas[0]
        self.FECHA_FIN = fechas[-1]

    def set_numero_permiso(self):
        """Establece el numero de permiso.
            (No se ha definido como se obtendra el permiso.
            mientras se harcodea uno.)
        """
        df = self.DATAFRAME.copy()
        numero = [str(e) for e in df['NumeroPermisoCREProveedor'].dropna().unique()]
        self.NUMERO_PERMISO = "H/20914/COM/2018" # O la variable numero cuando se defina donde se obtiene el permiso.
        self.validar_NUMERO_PERMISO()
    
    def validar_NUMERO_PERMISO(self):
        """Compara que el permiso sea valido.
            (- Segun el '.xsd' oficial y adaptado a python.)
        """
        permiso = self.NUMERO_PERMISO
        exp = "(CNE|H|PL)/[0-9]{4,6}/(DIS|COM)/(OM/)?[0-9]{4}"

        if permiso is None:
            raise ValueError(f"El PermisoCre tiene un valor de None: -> {permiso}")

        if not re.match(exp, permiso):
            raise ValueError(f"El permiso '{permiso}' no corresponde al patron '{exp}'.")


    def json_inicial(self):
        """Crea una plantilla para iniciar el documento json. 
            (solo en memoria.)
        """
        self.JSON_INICIAL = {
            self.ATRIB_PERMISO: {
                self.ATRIB_FECHA: [],
                self.ATRIB_NUMERO: self.NUMERO_PERMISO,
                self.ATRIB_FECHA_INICIO: self.FECHA_INICIO,
                self.ATRIB_FECHA_FIN: self.FECHA_FIN,
                self.ATRIB_TIPO_REPORTE: self.TIPO_REPORTE
            }
        }


    def crear_json(self, dataframe: DataFrame):
        "Conjunto de funciones que crean el json inicial."

        try:
            self.set_dataframe(dataframe)
            print("[INFO] - DataFrame establecido.")
            self.set_fechas_unicas()
            print(f"[INFO] - Se obtubieron las fechas del documento.")
            self.set_fechainicio_fechafin()
            print(f"[INFO] - Se obtubieron las fechas de inicio y fin.")
            self.set_numero_permiso()
            print(f"[INFO] - Se establecio el numero de permiso.")
            self.set_conjuntos_productos()
            print(f"[INFO] - Se obtubieron los productos.")
            self.json_inicial()
            print(f"[INFO] - JSON Inicial creado.")
        except Exception as e:
            print(
                "[ERROR] - Ocurrio el siguiente error al crear el Json Inicial.",
                "DETALLES:",
                f"{e}"
            )
            raise

    def set_datos_fila(self, fila: DataFrame):
        self.COSTO_FLETE = None if pandas.isna(fila[self.HEAD_COSTO_FLETE]) else math.floor(fila[self.HEAD_COSTO_FLETE]*100)/100
        self.NUMERO_PERMISO_CRE_CLIENTE = None if pandas.isna(fila[self.HEAD_NUMERO_PERMISO_CRE_CLIENTE]) else str(fila[self.HEAD_NUMERO_PERMISO_CRE_CLIENTE])
        self.PRECIO_VENTA = None if pandas.isna(fila[self.HEAD_PRECIO_VENTA]) else math.floor(fila[self.HEAD_PRECIO_VENTA]*100)/100
        self.VOLUMEN_VENDIDO = None if pandas.isna(fila[self.HEAD_VOLUMEN_VENDIDO]) else math.floor(fila[self.HEAD_VOLUMEN_VENDIDO]*100)/100
        self.ENTIDAD = False if pandas.isna(fila[self.HEAD_ENTIDAD]) else str(fila[self.HEAD_ENTIDAD])
        self.MUNICIPIO = False if pandas.isna(fila[self.HEAD_MUNICIPIO]) else str(fila[self.HEAD_MUNICIPIO])
        self.PRECIO_DESCUENTO_INCLUIDO = None if pandas.isna(fila[self.HEAD_PRECIO_DESCUENTO_INCLUIDO]) else math.floor(fila[self.HEAD_PRECIO_DESCUENTO_INCLUIDO]*100)/100
        self.PERMISO_TRANSPORTISTA = None if pandas.isna(fila[self.HEAD_PERMISO_TRANSPORTISTA]) else str(fila[self.HEAD_PERMISO_TRANSPORTISTA])
        self.PRECIO_COMPRA = None if pandas.isna(fila[self.HEAD_PRECIO_COMPRA]) else math.floor(fila[self.HEAD_PRECIO_COMPRA]*100)/100
        self.VOLUMEN_COMPRADO = None if pandas.isna(fila[self.HEAD_VOLUMEN_COMPRADO]) else math.floor(fila[self.HEAD_VOLUMEN_COMPRADO]*100)/100
        self.NUMERO_PERMISO_CRE_PROVEEDOR = None if pandas.isna(fila[self.HEAD_NUMERO_PERMISO_CRE_PROVEEDOR]) else str(fila[self.HEAD_NUMERO_PERMISO_CRE_PROVEEDOR])

    def lista_ventas_permisionario(self, dataframe: DataFrame) -> Optional[List[Dict[str, Any]]]:
        lista_diccionarios = []
        for i, fila in dataframe.iterrows():
            self.set_datos_fila(fila)

            if str(fila[self.HEAD_TIPO_MOVIMIENTO]).lower() == "venta":
                plantilla = {
                    self.ATRIB_FLETE_PERMISIONARIO_VENTA: self.COSTO_FLETE,
                    self.ATRIB_NUMERO_PERMISO_CRE_CLIENTE: self.NUMERO_PERMISO_CRE_CLIENTE,
                    self.ATRIB_PRECIO_VENTA: self.PRECIO_VENTA,
                    self.ATRIB_VOLUMEN_VENDIDO: self.VOLUMEN_VENDIDO,
                    self.ATRIB_ENTIDAD: self.ENTIDAD,
                    self.ATRIB_MUNICIPIO: self.MUNICIPIO
                }
                lista_diccionarios.append(plantilla)
        
        if len(lista_diccionarios ) > 0:
            return lista_diccionarios
        return None    

    def lista_compras_permisionario(self, dataframe: DataFrame) -> List:
        lista_diccionarios = []
        for i, fila in dataframe.iterrows():
            self.set_datos_fila(fila)

            if str(fila[self.HEAD_TIPO_MOVIMIENTO]).lower() == "compra":
                plantilla = {
                    self.ATRIB_FLETE_PERMISIONARIO_COMPRA: {
                      self.ATRIB_COSTO_FLETE: self.COSTO_FLETE,
                      self.ATRIB_PERMISO_TRANSPORTISTA: self.PERMISO_TRANSPORTISTA,
                      self.ATRIB_VALUE_FLETE: self.VALUE_FLETE
                    },
                    self.ATRIB_DESCUENTO_PERMISIONARIO_COMPRA: {
                      self.ATRIB_PRECIO_DESCUENTO_INCLUIDO: self.PRECIO_DESCUENTO_INCLUIDO,
                      self.ATRIB_OTRO_TIPO_DESCUENTO: self.OTRO_TIPO_DESCUENTO,
                      self.ATRIB_TIPO_DESCUENTO_ID: self.TIPO_DESCUENTO_ID,
                      self.ATRIB_VALUE_DESCUENTO: self.VALUE_DESCUENTO
                    },
                    self.ATRIB_PRECIO_COMPRA: self.PRECIO_COMPRA,
                    self.ATRIB_VOLUMEN_COMPRADO: self.VOLUMEN_COMPRADO,
                    self.ATRIB_NUMERO_PERMISO_CRE_PROVEEDOR: self.NUMERO_PERMISO_CRE_PROVEEDOR
                }
                lista_diccionarios.append(plantilla)
        
        if len(lista_diccionarios ) > 0:
            return lista_diccionarios
        return None



    def set_conjuntos_productos(self):
        df = self.DATAFRAME
        conjuntos = (
            df[[self.HEAD_PRODUCTO, self.HEAD_SUBPRODUCTO]]
            .dropna(subset=[self.HEAD_PRODUCTO, self.HEAD_SUBPRODUCTO])
            .drop_duplicates()
            .apply(tuple, axis=1)
            .tolist()
        )
        self.CONJUNTOS_PRODUCTOS = conjuntos
        

    def filtrar_dataframe(self, fecha, producto, subproducto) -> DataFrame:
        df = self.DATAFRAME[
            (self.DATAFRAME[self.HEAD_DIA_A_REPORTAR] == fecha) &
            (self.DATAFRAME[self.HEAD_PRODUCTO] == producto) &
            (self.DATAFRAME[self.HEAD_SUBPRODUCTO] == subproducto)
        ]
        return df
    

    def json_salida(self):
        lista_fechas = self.JSON_INICIAL[self.ATRIB_PERMISO][self.ATRIB_FECHA]
        for fecha in self.FECHAS_UNICAS:
            for conjunto in self.CONJUNTOS_PRODUCTOS:
                df = self.filtrar_dataframe(fecha, conjunto[0], conjunto[1])
                if not df.empty:
                    #print(pandas.DataFrame(df).to_string())
                    plantilla = {
                        self.ATRIB_PRODUCTO: [
                            {
                                self.ATRIB_INVENTARIO: None,
                                self.ATRIB_VENTAS_NACIONAL: [
                                    {
                                        self.ATRIB_USUARIO_FINAL: [] or None,
                                        self.ATRIB_PERMISIONARIO_CRE_CLIENTE: self.lista_ventas_permisionario(df)
                                    }
                                ],
                                self.ATRIB_EXPORTACION: [] or None,
                                self.ATRIB_COMPRAS_NACIONAL: [
                                    {
                                        self.ATRIB_REFINERIA: None,
                                        self.ATRIB_PERMISIONARIO_CRE_PROVEEDOR: self.lista_compras_permisionario(df)
                                    }
                                ],
                                self.ATRIB_IMPORTACION: [] or None,
                                self.ATRIB_PRODUCTO_ID: conjunto[0],
                                self.ATRIB_SUBPRODUCTO_ID: conjunto[1]

                            }
                        ],
                        self.ATRIB_DIA_A_REPORTAR: fecha
                    }
                    lista_fechas.append(plantilla)


# -------------------- TEST --------------------
    def lista_ventas_permisionario_test(self, dataframe: DataFrame) -> Optional[List[Dict[str, Any]]]:
        lista_diccionarios = []
        for i, fila in dataframe.iterrows():
            self.set_datos_fila(fila)

            if str(fila[self.HEAD_TIPO_MOVIMIENTO]).lower() == "venta":
                plantilla = {
                    #self.ATRIB_FLETE_PERMISIONARIO_VENTA: None,
                    self.ATRIB_NUMERO_PERMISO_CRE_CLIENTE: self.NUMERO_PERMISO_CRE_CLIENTE,
                    self.ATRIB_PRECIO_VENTA: self.PRECIO_VENTA,
                    self.ATRIB_VOLUMEN_VENDIDO: self.VOLUMEN_VENDIDO,
                    #self.ATRIB_ENTIDAD: self.ENTIDAD,
                    #self.ATRIB_MUNICIPIO: self.MUNICIPIO
                }
                lista_diccionarios.append(plantilla)
        
        if len(lista_diccionarios ) > 0:
            return lista_diccionarios
        return None
    
    def lista_compras_permisionario_test(self, dataframe: DataFrame) -> List:
        lista_diccionarios = []
        for i, fila in dataframe.iterrows():
            self.set_datos_fila(fila)

            if str(fila[self.HEAD_TIPO_MOVIMIENTO]).lower() == "compra":
                plantilla = {
                    #self.ATRIB_FLETE_PERMISIONARIO_COMPRA: {
                    #  self.ATRIB_COSTO_FLETE: self.COSTO_FLETE,
                    #  self.ATRIB_PERMISO_TRANSPORTISTA: self.PERMISO_TRANSPORTISTA,
                    #  self.ATRIB_VALUE_FLETE: self.VALUE_FLETE
                    #},
                    #self.ATRIB_DESCUENTO_PERMISIONARIO_COMPRA: {
                    #  self.ATRIB_PRECIO_DESCUENTO_INCLUIDO: self.PRECIO_DESCUENTO_INCLUIDO,
                    #  self.ATRIB_OTRO_TIPO_DESCUENTO: self.OTRO_TIPO_DESCUENTO,
                    #  self.ATRIB_TIPO_DESCUENTO_ID: self.TIPO_DESCUENTO_ID,
                    #  self.ATRIB_VALUE_DESCUENTO: self.VALUE_DESCUENTO
                    #},
                    self.ATRIB_PRECIO_COMPRA: self.PRECIO_COMPRA,
                    self.ATRIB_VOLUMEN_COMPRADO: self.VOLUMEN_COMPRADO,
                    self.ATRIB_NUMERO_PERMISO_CRE_PROVEEDOR: self.NUMERO_PERMISO_CRE_PROVEEDOR
                }
                lista_diccionarios.append(plantilla)
        
        if len(lista_diccionarios ) > 0:
            return lista_diccionarios
        return None

    def json_salida_test(self):
        lista_fechas = self.JSON_INICIAL[self.ATRIB_PERMISO][self.ATRIB_FECHA]
        for fecha in self.FECHAS_UNICAS:
            for conjunto in self.CONJUNTOS_PRODUCTOS:
                df = self.filtrar_dataframe(fecha, conjunto[0], conjunto[1])
                if not df.empty:
                    #print(pandas.DataFrame(df).to_string())
                    plantilla = {
                        self.ATRIB_PRODUCTO: [
                            {
                                #self.ATRIB_INVENTARIO: None,
                                self.ATRIB_VENTAS_NACIONAL: [
                                    {
                                        #self.ATRIB_USUARIO_FINAL: [] or None,
                                        self.ATRIB_PERMISIONARIO_CRE_CLIENTE: self.lista_ventas_permisionario_test(df)
                                    }
                                ],
                                #self.ATRIB_EXPORTACION: [] or None,
                                self.ATRIB_COMPRAS_NACIONAL: [
                                    {
                                        #self.ATRIB_REFINERIA: None,
                                        self.ATRIB_PERMISIONARIO_CRE_PROVEEDOR: self.lista_compras_permisionario(df)
                                    }
                                ],
                                #self.ATRIB_IMPORTACION: [] or None,
                                self.ATRIB_PRODUCTO_ID: conjunto[0],
                                self.ATRIB_SUBPRODUCTO_ID: conjunto[1]

                            }
                        ],
                        self.ATRIB_DIA_A_REPORTAR: fecha
                    }
                    lista_fechas.append(plantilla)

# -------------------- TEST END--------------------

    def save_json(self) -> None:
            with open(r"storage\reports\datos_cre.json", "w", encoding="utf-8") as f:
                json.dump(self.JSON_INICIAL, f, indent=4, ensure_ascii=False)
        

def main(dataframe: DataFrame, estado: bool = False):

    datos = Datos()
    datos.crear_json(dataframe)

    if not estado:
        datos.json_salida()
    else:
        datos.json_salida_test()
        
    print("[INFO] - Json definitivo creado.")
    datos.save_json()
    print("[INFO] - Json definitivo guardado.")
    if datos.JSON_INICIAL is None:
        raise RuntimeError("No se pudo generar el JSON")
    return datos.JSON_INICIAL

        

if __name__ == '__main__':
    st.title("Conversor Excel a JSON")

    estado = st.checkbox("Modo test.")
    st.write(">>", estado)
    archivo = st.file_uploader("Sube tu Excel", type=["xlsx", "xls"])

    if archivo:
        try:
            json_data = main(archivo, estado)

            json_str = json.dumps(
                json_data,
                indent=4,
                ensure_ascii=False
            )

            st.download_button(
                label="Descargar JSON",
                data=json_str,
                file_name="salida.json",
                mime="application/json"
            )

        except Exception as e:
            st.error(f"❌ No se pudo generar el archivo:\n{e}")