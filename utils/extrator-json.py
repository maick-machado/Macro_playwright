import xml.etree.ElementTree as ET
import json  # Usado para manipular e salvar dados no formato JSON


def etree_to_dict(treenode):
    """
    Converte uma árvore de elementos XML para um dicionário Python.

    Args:
        treenode (xml.etree.ElementTree.Element): O nó raiz da árvore XML.

    Returns:
        dict: Um dicionário representando a estrutura e os dados do XML.
    """
    # Remove o namespace (ex: {http://www.tesouro.gov.br...}) da tag
    # para deixar a chave do dicionário mais limpa.
    tag = treenode.tag.split("}")[-1] if "}" in treenode.tag else treenode.tag

    d = {tag: {} if treenode.attrib else None}
    children = list(treenode)

    if children:
        dd = {}
        for dc in map(etree_to_dict, children):
            for k, v in dc.items():
                # Se a chave já existe, transforma em uma lista para agrupar elementos repetidos
                if k in dd:
                    if not isinstance(dd[k], list):
                        dd[k] = [dd[k]]
                    dd[k].append(v)
                else:
                    dd[k] = v
        d = {tag: dd}

    # Se o elemento tiver texto, adiciona ao dicionário
    if treenode.text and treenode.text.strip():
        text = treenode.text.strip()
        if children or treenode.attrib:
            if text:
                d[tag]["text"] = text
        else:
            d[tag] = text

    return d


def main():
    """
    Função principal que carrega, analisa o XML e salva o resultado em um arquivo JSON.
    """
    xml_file_path = "200232DDHU807057-00001.xml"
    json_file_path = "resultado.json"  # Nome do arquivo de saída

    try:
        # Analisa o arquivo XML
        tree = ET.parse(xml_file_path)
        # Obtém o elemento raiz do XML
        root = tree.getroot()

        # Converte o XML para um dicionário
        xml_dict = etree_to_dict(root)

        # --- SEÇÃO MODIFICADA PARA SALVAR O ARQUIVO ---
        # Abre o arquivo de saída em modo de escrita ('w')
        # encoding='utf-8' garante que caracteres especiais sejam salvos corretamente
        with open(json_file_path, "w", encoding="utf-8") as json_file:
            # Salva o dicionário no arquivo JSON com formatação legível
            json.dump(xml_dict, json_file, indent=4, ensure_ascii=False)

        print(f"Sucesso! O dicionário foi salvo no arquivo '{json_file_path}'")

    except FileNotFoundError:
        print(f"Erro: O arquivo '{xml_file_path}' não foi encontrado.")
    except ET.ParseError:
        print(
            f"Erro: Não foi possível analisar o arquivo XML. Verifique se o formato está correto."
        )
    except Exception as e:
        print(f"Ocorreu um erro inesperado: {e}")


# Executa a função principal quando o script é rodado
if __name__ == "__main__":
    main()
