import io
import pandas
from bs4 import BeautifulSoup
import os

##### Get the parameters
def getParametersDetails(rdl_xml_data):
    parameters = rdl_xml_data.find_all("ReportParameter")
    # for param in parameters:
    df_parameters= pandas.DataFrame({
            "parametername":[param["Name"] for param in parameters],
            "parameterDataType":[param.find("DataType").text for param in parameters],
            "dataset":[param.find("DataSetName").text for param in parameters],
            "valueField":[param.find("ValueField").text for param in parameters]
        })
    return df_parameters

##### Get the datasets
def getDatasetDetails(rdl_xml_data):
    datasets=rdl_xml_data.find_all("DataSet")
    df_datasets=pandas.DataFrame({
        "dataSetName":[dataset["Name"] for dataset in datasets],
        "dataSourceName":[dataset.find("DataSourceName").text for dataset in datasets],
        "sourceTxt":[dataset.find("CommandText").text for dataset in datasets]
    })
    return df_datasets

####Get the used fields details
def getUsedFiledsFrom(rdl_xml_data):
    
    used_fields = []
    field=""
    dataset=""
    for tag in rdl_xml_data.find_all():
        if tag.string and "Fields!" in tag.string:
            start_pos = 0
            while True:
                start_pos = tag.string.find("Fields!", start_pos)
                if start_pos == -1:
                    break
                end_pos = tag.string.find(".Value", start_pos)
                if end_pos == -1:
                    break
                field = tag.string[start_pos+len("Fields!"):end_pos].strip()

                dataset_start_pos=tag.string.find('"',end_pos)
                if dataset_start_pos==-1:
                    dataset=""
                else:
                    dataset_end_pos=tag.string.find('"',dataset_start_pos+1)
                    dataset=tag.string[dataset_start_pos+1:dataset_end_pos].strip()

                # if field not in used_fields[0]:
                if not any(tup[0]==field for tup in used_fields):
                    used_fields.append((field,dataset))
                start_pos = end_pos + len(".Value")
    df_used_fields=pandas.DataFrame(used_fields,columns=["FieldName","Dataset"])
    return df_used_fields

####get the visibility conditions
def getVisibilitySynapse(rdl_xml_data):
    vis_conditions = []
    rows = []
    for tag in rdl_xml_data.find_all('Visibility'):
        # Build the tree path from root to this tag, including attributes
        path = []
        current = tag
        while current is not None and hasattr(current, 'name'):
            path.append((current.name, dict(current.attrs)))
            current = current.parent
        path = list(reversed(path))
        att_list = [item[1] for item in path]
        name_list = [item.get("Name") for item in att_list if "Name" in item]
        expression_path = "/".join(name_list)
        rows.append({
            "path": expression_path,
            "type": path[-2][0],
            "expression": tag.find("Hidden")
        })
    df_visibility_conditions = pandas.DataFrame(rows, columns=["path", "type", "fieldIndex", "expression"])
    return df_visibility_conditions

###get the chart data sources
def getChartDatasources(rdl_xml_data):
    chart_data_sources = []
    for chart in rdl_xml_data.find_all("Chart"):
        if chart is not None and hasattr(chart, "Name"):
             chart_id=chart.name
        data_source = chart.find("DataSetName")
        if data_source:
            chart_data_sources.append((chart_id,data_source.text))
    df_chart_data_sources = pandas.DataFrame(chart_data_sources, columns=["chartid","DataSetName"])
    return df_chart_data_sources

#main program
def createRDLSynapse(rdl_path):
    try:
        with open(rdl_path,"r", encoding="utf-8") as rdl:
            rdl_defination=rdl.read()
            
        rdl_xml_data=BeautifulSoup(rdl_defination,"lxml-xml")
        usedParameters=getParametersDetails(rdl_xml_data)
        usedDatasets=getDatasetDetails(rdl_xml_data)
        usedFields=getUsedFiledsFrom(rdl_xml_data)
        vis_conditions=getVisibilitySynapse(rdl_xml_data)
        graphSources=getChartDatasources(rdl_xml_data)
        excel_path=os.path.join(os.path.dirname(rdl_path),os.path.splitext(os.path.basename(rdl_path))[0] + "_report_schema_analysis.xlsx")

        with pandas.ExcelWriter(excel_path) as wb:
            usedParameters.to_excel(wb,sheet_name="Parameters",index=False)
            usedDatasets.to_excel(wb,sheet_name="Datasets",index=False)
            usedFields.to_excel(wb,sheet_name="UsedFields",index=False)
            vis_conditions.to_excel(wb,sheet_name="Visibility Conditions",index=False)
            graphSources.to_excel(wb,sheet_name="Chart DataSources",index=False)
        return True
    except Exception as e:
        print(f"Error occurred while creating RDL Synapse: {e}")
        return False


#execution lines
rdl_path=r""

if os.path.isdir(rdl_path):
    rdllist=[os.path.join(rdl_path,file) for file in os.listdir(rdl_path) if file.lower().endswith(".rdl")]
    for rdl in rdllist:
        if createRDLSynapse(os.path.abspath(rdl)):
            print(f"RDL Synapse for {rdl} created successfully.")
        else:
            print(f"Failed to create RDL Synapse for {rdl}.")
elif os.path.isfile(rdl_path) and rdl_path.lower().endswith(".rdl"):
    if createRDLSynapse(os.path.abspath(rdl_path)):
        print(f"RDL Synapse for {rdl_path} created successfully.")
    else:
        print(f"Failed to create RDL Synapse for {rdl_path}.")
elif os.path.exists(rdl_path):
    print("provided file type is not rdl")
else:
    print("not a valid path")