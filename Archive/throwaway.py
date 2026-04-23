import xml.etree.ElementTree as ET

xml_text = open("agile_all_classes_raw.xml", encoding="utf-8").read()
root = ET.fromstring(xml_text)

classes = root.findall(".//class")

print("Total classes found:", len(classes))

for c in classes:
    nodeId = c.findtext("nodeId")
    apiName = c.findtext("apiName")
    displayName = c.findtext("displayName")
    abstract = c.findtext("abstractClass")

    print(f"{nodeId:>12} | {apiName:40} | {displayName:30} | abstract={abstract}")