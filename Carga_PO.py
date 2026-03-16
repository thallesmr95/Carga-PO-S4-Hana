import os
import pandas as pd
import requests
from typing import Dict, Any, List

Cabecalho = {
    "ChaveExterna": "ExternalKey",
    "TipoPedidoCompra": "PurchaseOrderType",
    "Empresa": "CompanyCode",
    "OrganizacaoCompras": "PurchasingOrganization",
    "GrupoCompras": "PurchasingGroup",
    "Fornecedor": "Supplier",
    "FornecedorSupridor": "SupplyingSupplier",
    "ParteFaturamento": "InvoicingParty",
    "CondicaoPagamento": "PaymentTerms",
    "Inconterms": "IncotermsVersion",
    "MoedaDocumento": "DocumentCurrency",
    "Idioma": "Language",
}

Tab_Itens = {
    "ChaveExterna": "ExternalKey",
    "ItemPedidoCompra": "PurchaseOrderItem",
    "CategoriaPedidoCompra": "PurchaseOrderCategory",
    "Empresa": "CompanyCode",
    "Centro": "Plant",
    "Material": "Material",
    "GrupoMaterial": "MaterialGroup",
    "TextoItem": "PurchaseOrderItemText",
    "CategoriaAtribuicao": "AccountAssignmentCategory",
    "LancamentoConsumo": "ConsumptionPosting",
    "Quantidade": "OrderQuantity",
    "UM": "PurchaseOrderQuantityUnit",
    "PrecoLiquido": "NetPriceAmount",
    "Moeda": "DocumentCurrency",
    "QtdBasePreco": "NetPriceQuantity",
    "UMPreco": "OrderPriceUnit",
    "DataPreco": "PurgDocPriceDate",
}

MAP_AA = {
    "ChaveExterna": "ExternalKey",
    "ItemPedidoCompra": "PurchaseOrderItem",
    "NumeroAtribuicao": "AccountAssignmentNumber",
    "CentroCusto": "CostCenter",
    "ContaRazao": "GLAccount",
    "CentroLucro": "ProfitCenter",
    "Quantidade": "Quantity",
    "UM": "OrderQuantityUnit",
    "Moeda": "DocumentCurrency",
}

MAP_PRICING = {
    "ChaveExterna": "ExternalKey",
    "ItemPedidoCompra": "PurchaseOrderItem",
    "TipoCondicao": "ConditionType",
    "ValorCondicao": "ConditionRateAmount",
    "MoedaCondicao": "ConditionCurrency",
    "QuantidadeCondicao": "ConditionQuantity",
    "UMCondicao": "ConditionQuantityUnit",
}

MAP_SCHED = {
    "ChaveExterna": "ExternalKey",
    "ItemPedidoCompra": "PurchaseOrderItem",
    "LinhaRemessa": "ScheduleLine",
    "DataEntrega": "ScheduleLineDeliveryDate",
    "QuantidadeRemessa": "ScheduleLineOrderQuantity",
    "UM": "PurchaseOrderQuantityUnit",
}

BASE = "https://my433899.s4hana.cloud.sap:443"
ROOT = "/sap/opu/odata4/sap/api_purchaseorder_2/srvd_a2x/sap/purchaseorder/0001"
PO_COLLECTION = f"{BASE}{ROOT}/PurchaseOrder"

USERNAME = "PORTAL"
PASSWORD = "teste123"
EXCEL_PATH = r"C:\Users\trodrigues\Documents\Carga PO S4 HANA\template_carga_PO_API_PURCHASEORDER_2.xlsx"
RESULTADO_PATH = "resultado_carga_po.xlsx"


def get_session_and_csrf():
    s = requests.Session()
    s.auth = (USERNAME, PASSWORD)

    url = PO_COLLECTION + "?$top=1"
    headers = {"x-csrf-token": "Fetch", "Accept": "application/json"}

    r = s.get(url, headers=headers)
    r.raise_for_status()

    token = r.headers.get("x-csrf-token")
    if not token:
        raise RuntimeError("CSRF token não retornou. Verifique autenticação/permissão.")

    return s, token


def req_one(df: pd.DataFrame, ext: Any, item: Any, sheet: str) -> Dict[str, Any]:
    x = df[(df["ExternalKey"] == ext) & (df["PurchaseOrderItem"] == item)]
    if x.empty:
        raise ValueError(f"Não encontrou dados em {sheet} para ExternalKey={ext}, Item={item}")
    return x.iloc[0].to_dict()


def build_payload(h: Dict[str, Any], items: List[Dict[str, Any]]) -> Dict[str, Any]:
    return {
        "PurchaseOrderType": h["PurchaseOrderType"],
        "CompanyCode": h["CompanyCode"],
        "PurchasingOrganization": h["PurchasingOrganization"],
        "PurchasingGroup": h["PurchasingGroup"],
        "Supplier": h["Supplier"],
        "SupplyingSupplier": h["SupplyingSupplier"],
        "InvoicingParty": h["InvoicingParty"],
        "PaymentTerms": h["PaymentTerms"],
        "IncotermsVersion": h["IncotermsVersion"],
        "DocumentCurrency": h["DocumentCurrency"],
        "Language": h.get("Language", "PT"),
        "_PurchaseOrderItem": items
    }


def post_po(session: requests.Session, csrf: str, payload: Dict[str, Any]) -> Dict[str, Any]:
    headers = {
        "Content-Type": "application/json",
        "Accept": "application/json",
        "x-csrf-token": csrf
    }
    r = session.post(PO_COLLECTION, headers=headers, json=payload)
    if r.status_code >= 400:
        raise RuntimeError(f"HTTP {r.status_code}: {r.text}")
    return r.json()


def carregar_externalkeys_ja_processadas(resultado_path: str) -> dict:
    external_keys_processados = {}

    if os.path.exists(resultado_path):
        df_resultado_antigo = pd.read_excel(resultado_path)

        if "ExternalKey" in df_resultado_antigo.columns:
            if "Status" in df_resultado_antigo.columns:
                df_resultado_antigo["Status"] = (
                    df_resultado_antigo["Status"]
                    .astype(str)
                    .str.strip()
                    .str.upper()
                )
                df_resultado_antigo = df_resultado_antigo[df_resultado_antigo["Status"] == "OK"]

            for _, row in df_resultado_antigo.iterrows():
                ext = str(row["ExternalKey"]).strip()
                po = str(row.get("PurchaseOrderCreated", "")).strip()
                external_keys_processados[ext] = po
                
    return external_keys_processados


def normalizar_item(x) -> str:
    return str(int(float(x))).zfill(5)


def main():
    df_h = pd.read_excel(EXCEL_PATH, sheet_name="PO_Header").rename(columns=Cabecalho)
    df_i = pd.read_excel(EXCEL_PATH, sheet_name="PO_Item").rename(columns=Tab_Itens)
    df_a = pd.read_excel(EXCEL_PATH, sheet_name="PO_AccountAssignment").rename(columns=MAP_AA)
    df_p = pd.read_excel(EXCEL_PATH, sheet_name="PO_Pricing").rename(columns=MAP_PRICING)
    df_s = pd.read_excel(EXCEL_PATH, sheet_name="PO_ScheduleLine").rename(columns=MAP_SCHED)

    for df in (df_h, df_i, df_a, df_p, df_s):
        if "ExternalKey" in df.columns:
            df["ExternalKey"] = df["ExternalKey"].astype(str).str.strip()

    for df in (df_i, df_a, df_p, df_s):
        if "PurchaseOrderItem" in df.columns:
            df["PurchaseOrderItem"] = df["PurchaseOrderItem"].apply(normalizar_item)

    external_keys_processados = carregar_externalkeys_ja_processadas(RESULTADO_PATH)

    session, csrf = get_session_and_csrf()

    results = []

    for _, hrow in df_h.iterrows():
        ext = str(hrow["ExternalKey"]).strip()
        header = hrow.to_dict()

        # Bloqueia recriação se já existir no arquivo de resultados com sucesso
        if ext in external_keys_processados:
            po_existente = external_keys_processados.get(ext, "")
            results.append({
                "ExternalKey": ext,
                "Status": "ERRO",
                "Message": f"ExternalKey {ext} já existe no arquivo resultado_carga_po.xlsx. Pedido já criado: {po_existente}"
            })
            continue

        # Correções de formato para SAP
        header["PurchasingGroup"] = str(header["PurchasingGroup"]).split(".")[0].zfill(3)
        header["Supplier"] = str(header["Supplier"]).split(".")[0]
        header["SupplyingSupplier"] = str(header["SupplyingSupplier"]).split(".")[0]
        header["InvoicingParty"] = str(header["InvoicingParty"]).split(".")[0]
        header["CompanyCode"] = str(header["CompanyCode"])
        header["IncotermsVersion"] = str(header.get("IncotermsVersion", "")).split(".")[0].strip()

        item_rows = df_i[df_i["ExternalKey"] == ext]
        if item_rows.empty:
            results.append({
                "ExternalKey": ext,
                "Status": "ERRO",
                "Message": "Sem itens"
            })
            continue

        items_payload = []

        for _, it in item_rows.iterrows():
            item_no = normalizar_item(it["PurchaseOrderItem"])

            aa = req_one(df_a, ext, item_no, "PO_AccountAssignment")
            pr = req_one(df_p, ext, item_no, "PO_Pricing")
            sl = req_one(df_s, ext, item_no, "PO_ScheduleLine")

            item_payload = {
                "PurchaseOrderItem": item_no,
                "PurchaseOrderCategory": it.get("PurchaseOrderCategory", "F"),
                "CompanyCode": str(it["CompanyCode"]),
                "Plant": it["Plant"],
                "Material": it["Material"],
                "MaterialGroup": it["MaterialGroup"],
                "PurchaseOrderItemText": it["PurchaseOrderItemText"],
                "AccountAssignmentCategory": it["AccountAssignmentCategory"],
                "ConsumptionPosting": it.get("ConsumptionPosting", "V"),
                "OrderQuantity": float(it["OrderQuantity"]),
                "PurchaseOrderQuantityUnit": it["PurchaseOrderQuantityUnit"],
                "NetPriceAmount": float(it["NetPriceAmount"]),
                "DocumentCurrency": it["DocumentCurrency"],
                "NetPriceQuantity": float(it.get("NetPriceQuantity", 1)),
                "OrderPriceUnit": it["OrderPriceUnit"],
                "PurgDocPriceDate": str(it["PurgDocPriceDate"])[:10],

                "_PurOrdAccountAssignment": [
                    {
                        "AccountAssignmentNumber": str(aa["AccountAssignmentNumber"]),
                        "CostCenter": aa["CostCenter"],
                        "GLAccount": str(aa["GLAccount"]).split(".")[0],
                        "ProfitCenter": aa["ProfitCenter"],
                        "Quantity": float(aa["Quantity"]),
                        "OrderQuantityUnit": aa["OrderQuantityUnit"],
                        "DocumentCurrency": aa["DocumentCurrency"]
                    }
                ],

                "_PurOrdPricingElement": [
                    {
                        "ConditionType": pr["ConditionType"],
                        "ConditionRateAmount": float(pr["ConditionRateAmount"]),
                        "ConditionCurrency": pr["ConditionCurrency"],
                        "ConditionQuantity": float(pr.get("ConditionQuantity", 1)),
                        "ConditionQuantityUnit": pr["ConditionQuantityUnit"]
                    }
                ],

                "_PurchaseOrderScheduleLineTP": [
                    {
                        "ScheduleLine": str(sl["ScheduleLine"]).split(".")[0],
                        "ScheduleLineDeliveryDate": str(sl["ScheduleLineDeliveryDate"])[:10],
                        "ScheduleLineOrderQuantity": float(sl["ScheduleLineOrderQuantity"]),
                        "PurchaseOrderQuantityUnit": sl["PurchaseOrderQuantityUnit"]
                    }
                ]
            }

            items_payload.append(item_payload)

        payload = build_payload(header, items_payload)

        try:
            resp = post_po(session, csrf, payload)
            po_criado = resp.get("PurchaseOrder")

            results.append({
                "ExternalKey": ext,
                "Status": "OK",
                "PurchaseOrderCreated": po_criado
            })

            # atualiza em memória para bloquear duplicidade na mesma execução
            external_keys_processados[ext] = po_criado

        except Exception as e:
            results.append({
                "ExternalKey": ext,
                "Status": "ERRO",
                "Message": str(e)
            })

    out = pd.DataFrame(results)

    
    try:
        out.to_excel(RESULTADO_PATH, index=False)
        print(f"Concluído. Atualizado: {RESULTADO_PATH}")

    except PermissionError:
        print(f"Não foi possível salvar em {RESULTADO_PATH} porque o arquivo está aberto. Feche o arquivo e execute novamente.")


if __name__ == "__main__":
    main()