from pioda_utils import AnchorNameWrapper
import pandas as pd


SCREENING_ASSAY_PARAMS = {
                            'pSTAT5':
                                {
                                    'Activated PBMC': [
                                        AnchorNameWrapper([r'(CD4\+(?:PD1[+\-])?|CD3\+CD8\-(?:PD1[+\-])?|CD8\+(?:PD1[+\-])?|CD4\-|CD3\-CD56\+(?:PD1[+\-])?|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT5+","父群"]],"yes"),
                                        AnchorNameWrapper([["pSTAT5+","Parent"]],"yes"),
                                    ],
                                    'Activated Cyno PBMC': [
                                        AnchorNameWrapper([r'(CD4\+|CD8\+|CD3\+CD8\-|CD3\-CD56\+|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-|CD3\-CD16[\+\-]{1})\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT5+","父群"]],"yes"),
                                        AnchorNameWrapper([["pSTAT5+","Parent"]],"yes"),
                                    ],
                                    'Fresh PBMC': [
                                        AnchorNameWrapper([r'(CD4\-|CD3\+CD8\-FOXP3[+\-]|CD3\+CD8\-(?:PD1[+\-])?|CD4\+(?:PD1[+\-])?|CD8\+(?:PD1[+\-])?|CD3\-CD56\+|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-|CD3\-CD56 LOW|CD3\-CD56 HIGH|CD8\+CD56\+|myeloid|CD3\-CD16\+CD8\+)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT5+","父群"]],"yes"), AnchorNameWrapper([["pSTAT5+","Parent"]],"yes"),
                                    ],
                                    'Fresh Cyno PBMC': [
                                        AnchorNameWrapper([r'(CD4\+FOXP3[+\-]|CD3\-CD56\+|CD20\+|CD16\+|CD3\+CD4\-|CD4\+)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT5+","父群"]],"yes"), AnchorNameWrapper([["pSTAT5+","Parent"]],"yes"),
                                    ],
                                    'CMV stimulated PBMC': [
                                        AnchorNameWrapper([r'(CD4\+|CD3\+CD8\-|CD8\+tet\+|CD8\+tet\-)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        #    AnchorNameWrapper([['CD8', 'tet+', 'parent'],['CD8', 'tet+', '父群']], 'Yes'),
                                        #    AnchorNameWrapper([['CD8', 'tet+', 'event'],['CD8', 'tet+', '颗粒数']], 'Yes'),
                                        AnchorNameWrapper([["pSTAT5+","父群"]],"yes"), AnchorNameWrapper([["pSTAT5+","Parent"]],"yes")
                                    ],
                                    'Fresh+Activated PBMC': [
                                        AnchorNameWrapper([r'(CD4\+|CD8\+|CD3\-CD56\+)'], 'Yes'),
                                    ],
                                    "Activated B Cell": [
                                        AnchorNameWrapper([r'(CD4\-|CD4\+|CD3\+CD8\-|CD8\+|CD3\-CD56\+|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD19\+|CD4\+FOXP3\-)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT5+","父群"]],"yes"), AnchorNameWrapper([["pSTAT5+","Parent"]],"yes"),
                                    ],
                                    "Activated Mouse Splenocyte":[
                                        AnchorNameWrapper([r'(CD4\+(?:PD1[+\-])?|CD3\+CD8\-(?:PD1[+\-])?|CD8\+(?:PD1[+\-])?|CD4\-|CD3\-CD56\+(?:PD1[+\-])?|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT5+","父群"]],"yes"),
                                        AnchorNameWrapper([["pSTAT5+","Parent"]],"yes"),
                                    ],
                                    "Fresh Mouse Splenocyte":[
                                        AnchorNameWrapper([r'(CD4\+(?:PD1[+\-])?|CD3\+CD8\-(?:PD1[+\-])?|CD8\+(?:PD1[+\-])?|CD4\-|CD3\-CD56\+(?:PD1[+\-])?|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT5+","父群"]],"yes"),
                                        AnchorNameWrapper([["pSTAT5+","Parent"]],"yes"),
                                    ],
                                },
                            'pSTAT4':
                                {
                                    'Activated PBMC': [
                                        AnchorNameWrapper([r'(CD4\+|CD4\-|CD3\+CD8\-|CD8\+|CD3\-CD56\+|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT4+","父群"]],"yes"),
                                        AnchorNameWrapper([["pSTAT4+","Parent"]],"yes"),
                                    ],
                                    'Activated Cyno PBMC': [
                                        AnchorNameWrapper([r'(CD4\+|CD8\+|CD3\+CD8\-|CD3\-CD56\+|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-|CD3\-CD16[\+\-]{1})\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT4+","父群"]],"yes"),
                                        AnchorNameWrapper([["pSTAT4+","Parent"]],"yes"),
                                    ],
                                    'Fresh PBMC': [
                                        AnchorNameWrapper([r'(CD4\-|CD4\+|CD3\+CD8\-FOXP3\+|CD3\+CD8\-FOXP3\-|CD8\+|CD3\-CD56\+|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-|myeloid|CD19\+)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT4+","父群"]],"yes"),
                                        AnchorNameWrapper([["pSTAT4+","Parent"]],"yes"),
                                    ],
                                    'CMV stimulated PBMC': [
                                        AnchorNameWrapper([r'(CD4\+|CD3\+CD8\-|CD3\-CD56\+|CD8\+tet\+|CD8\+tet\-|CD8\-)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT4+","父群"]],"yes"),
                                        AnchorNameWrapper([["pSTAT4+","Parent"]],"yes"),
                                    ],
                                    "Activated Mouse Splenocyte":[
                                        AnchorNameWrapper([r'(CD4\+(?:PD1[+\-])?|CD3\+CD8\-(?:PD1[+\-])?|CD8\+(?:PD1[+\-])?|CD4\-|CD3\-CD56\+(?:PD1[+\-])?|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT4+","父群"]],"yes"),
                                        AnchorNameWrapper([["pSTAT4+","Parent"]],"yes"),
                                    ],
                                    "Fresh Mouse Splenocyte":[
                                        AnchorNameWrapper([r'(CD4\+(?:PD1[+\-])?|CD3\+CD8\-(?:PD1[+\-])?|CD8\+(?:PD1[+\-])?|CD4\-|CD3\-CD56\+(?:PD1[+\-])?|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT4+","父群"]],"yes"),
                                        AnchorNameWrapper([["pSTAT4+","Parent"]],"yes"),
                                    ],
                                },
                            'pSTAT3':
                                {
                                    'Activated PBMC': [
                                        AnchorNameWrapper([r'(CD4\+(?:PD1[+\-])?|CD3\+CD8\-(?:PD1[+\-])?|CD8\+(?:PD1[+\-])?|CD3\-CD56\+(?:PD1[+\-])?|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT3+","父群"]],"yes"),
                                        AnchorNameWrapper([["pSTAT3+","Parent"]],"yes"),
                                    ],
                                    'Activated Cyno PBMC': [
                                        AnchorNameWrapper([r'(CD4\+|CD8\+|CD3\+CD8\-|CD3\-CD56\+|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-|CD3\-CD16[\+\-]{1})\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT3+","父群"]],"yes"),
                                        AnchorNameWrapper([["pSTAT3+","Parent"]],"yes"),
                                    ],
                                    'Fresh PBMC': [
                                        AnchorNameWrapper([r'(CD4\-|CD19\+|CD3\+CD8\-FOXP3[+\-]|CD3\+CD8\-(?:PD1[+\-])?|CD4\+(?:PD1[+\-])?|CD8\+(?:PD1[+\-])?|CD3\-CD56\+|CD4\+FOXP3[+\-]|CD4\+CD25\+FOXP3\+|myeloid|CD8\+CD56\+|CD3\-CD16\+CD8\+)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT3+","父群"]],"yes"), AnchorNameWrapper([["pSTAT3+","Parent"]],"yes"),
                                    ],
                                    'Fresh Cyno PBMC': [
                                        AnchorNameWrapper([r'(CD4\+FOXP3[+\-]|CD3\-CD56\+|CD16\+|CD20\+|CD3\+CD4\-|CD4\+)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT3+","父群"]],"yes"), AnchorNameWrapper([["pSTAT3+","Parent"]],"yes"),
                                    ],
                                    'CMV stimulated PBMC': [
                                        AnchorNameWrapper([r'(CD4\+|CD3\+CD8\-|CD8\+tet\+|CD8\+tet\-)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT3+","父群"]],"yes"), AnchorNameWrapper([["pSTAT3+","Parent"]],"yes"),
                                        # AnchorNameWrapper([['CD8', 'tet+', 'parent'],['CD8', 'tet+', '父群']], 'Yes'),
                                        # AnchorNameWrapper([['CD8', 'tet+', 'event'],['CD8', 'tet+', '颗粒数']], 'Yes'),
                                    ],
                                    "Activated B Cell": [
                                        AnchorNameWrapper([r'(CD4\-|CD4\+|CD3\+CD8\-|CD8\+|CD3\-CD56\+|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-|CD3\-CD56 LOW|CD3\-CD56 HIGH|CD19\+)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT3+","父群"]],"yes"), AnchorNameWrapper([["pSTAT3+","Parent"]],"yes"),
                                    ],
                                    "Activated Mouse Splenocyte":[
                                        AnchorNameWrapper([r'(CD4\+(?:PD1[+\-])?|CD3\+CD8\-(?:PD1[+\-])?|CD8\+(?:PD1[+\-])?|CD4\-|CD3\-CD56\+(?:PD1[+\-])?|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT3+","父群"]],"yes"),
                                        AnchorNameWrapper([["pSTAT3+","Parent"]],"yes"),
                                    ],
                                    "Fresh Mouse Splenocyte":[
                                        AnchorNameWrapper([r'(CD4\+(?:PD1[+\-])?|CD3\+CD8\-(?:PD1[+\-])?|CD8\+(?:PD1[+\-])?|CD4\-|CD3\-CD56\+(?:PD1[+\-])?|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT3+","父群"]],"yes"),
                                        AnchorNameWrapper([["pSTAT3+","Parent"]],"yes"),
                                    ],
                                },
                            'pSTAT1':
                                {
                                    'Activated PBMC': [
                                        AnchorNameWrapper([r'(CD4\+|CD3\+CD8\-|CD8\+|CD3\-CD56\+|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT1+","父群"]],"yes"), AnchorNameWrapper([["pSTAT1+","Parent"]],"yes"),
                                    ],
                                    'Fresh PBMC': [
                                        AnchorNameWrapper([r'(CD4\-|CD4\+|CD3\+CD8\-FOXP3\+|CD3\+CD8\-FOXP3\-|CD8\+|CD3\-CD56\+|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-|CD3\-CD56 LOW|CD3\-CD56 HIGH|CD19\+)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT1+","父群"]],"yes"), AnchorNameWrapper([["pSTAT1+","Parent"]],"yes"),
                                    ],
                                    'CMV stimulated PBMC': [
                                        AnchorNameWrapper([r'(CD4\+|CD3\+CD8\-|CD8\+tet\+|CD8\+tet\-|CD3\-CD56\+)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT1+","父群"]],"yes"), AnchorNameWrapper([["pSTAT1+","Parent"]],"yes"),
                                        AnchorNameWrapper([['CD8', 'tet+', 'parent'],['CD8', 'tet+', '父群']], 'Yes'),
                                        AnchorNameWrapper([['CD8', 'tet+', 'event'],['CD8', 'tet+', '颗粒数']], 'Yes'),
                                    ],
                                    "Activated Mouse Splenocyte":[
                                        AnchorNameWrapper([r'(CD4\+(?:PD1[+\-])?|CD3\+CD8\-(?:PD1[+\-])?|CD8\+(?:PD1[+\-])?|CD4\-|CD3\-CD56\+(?:PD1[+\-])?|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT1+","父群"]],"yes"),
                                        AnchorNameWrapper([["pSTAT1+","Parent"]],"yes"),
                                    ],
                                    "Fresh Mouse Splenocyte":[
                                        AnchorNameWrapper([r'(CD4\+(?:PD1[+\-])?|CD3\+CD8\-(?:PD1[+\-])?|CD8\+(?:PD1[+\-])?|CD4\-|CD3\-CD56\+(?:PD1[+\-])?|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSTAT1+","父群"]],"yes"),
                                        AnchorNameWrapper([["pSTAT1+","Parent"]],"yes"),
                                    ],
                                },
                            'pSMAD':
                                {
                                    'Activated PBMC': [
                                        AnchorNameWrapper([r'(CD4\+|CD3\+CD8\-|CD8\-|CD8\+|CD3\-CD56\+|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSMAD+","父群"]],"yes"), AnchorNameWrapper([["pSMAD+","Parent"]],"yes"),
                                    ],
                                    'Fresh PBMC': [
                                        AnchorNameWrapper([r'(CD4\-|CD4\+|CD3\+CD8\-|CD8\+|CD3\-CD56\+|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-|CD3\-CD56 LOW|CD3\-CD56 HIGH|CD19\+)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSMAD+","父群"]],"yes"), AnchorNameWrapper([["pSMAD+","Parent"]],"yes"),
                                    ],
                                    'CMV stimulated PBMC': [
                                        AnchorNameWrapper([r'(CD4\+|CD3\+CD8\-|CD8\+tet\+|CD8\+tet\-|CD3\-CD56\+)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSMAD+","父群"]],"yes"), AnchorNameWrapper([["pSMAD+","Parent"]],"yes"),
                                        AnchorNameWrapper([['CD8', 'tet+', 'parent'],['CD8', 'tet+', '父群']], 'Yes'),
                                        AnchorNameWrapper([['CD8', 'tet+', 'event'],['CD8', 'tet+', '颗粒数']], 'Yes'),
                                    ],
                                    "Cell Line": [
                                        AnchorNameWrapper([r'(LivingCell)\|(MFI|Mean|Median|GeoMean|Event)'], 'Yes'),
                                        AnchorNameWrapper([["pSMAD+","父群"]],"yes"), AnchorNameWrapper([["pSMAD+","Parent"]],"yes"),
                                    ],
                                    "Activated Mouse Splenocyte":[
                                        AnchorNameWrapper([r'(CD4\+(?:PD1[+\-])?|CD3\+CD8\-(?:PD1[+\-])?|CD8\+(?:PD1[+\-])?|CD4\-|CD3\-CD56\+(?:PD1[+\-])?|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSMAD+","父群"]],"yes"),
                                        AnchorNameWrapper([["pSMAD+","Parent"]],"yes"),
                                    ],
                                    "Fresh Mouse Splenocyte":[
                                        AnchorNameWrapper([r'(CD4\+(?:PD1[+\-])?|CD3\+CD8\-(?:PD1[+\-])?|CD8\+(?:PD1[+\-])?|CD4\-|CD3\-CD56\+(?:PD1[+\-])?|CD4\+FOXP3\+|CD4\+CD25\+FOXP3\+|CD4\+FOXP3\-)\|(MFI|Mean|Median|GeoMean)'], 'Yes'),
                                        AnchorNameWrapper([["pSMAD+","父群"]],"yes"),
                                        AnchorNameWrapper([["pSMAD+","Parent"]],"yes"),
                                    ],
                                },
                            'iTreg':
                                {
                                    'Fresh CD4': [
                                        AnchorNameWrapper([r'(CD4\+FOXP3\+|CD4\+FOXP3\-|All Events|FOXP3\+/FOXP3\-)\|(Events|Ratio)'], 'Yes'),
                                        AnchorNameWrapper([r'^(?!.*FOXP3)(CD4\+)\|(Mean)'], 'Yes'),
                                        AnchorNameWrapper([["CD4+FOXP3+","Parent"]], 'Yes'),
                                    ],
                                },
                          'Proliferation':
                                {
                                    'Exhausted CD8': [
                                        AnchorNameWrapper([r'Fluorescence Top Reading'], 'Yes'),
                                    ],
                                },
                            'Grz B':
                                {
                                    'Activated CD8': [
                                        AnchorNameWrapper([r'(CD8\+|CD4\+)\|(MFI|Mean|GeoMean|Median|Event|颗粒数)'], 'Yes'),
                                        AnchorNameWrapper([['Grz', 'parent'], ['Grz','父群']], 'Yes'),
                                    ],
                                    'Fresh Pan T': [
                                        AnchorNameWrapper([r'(CD8\+|CD4\+)\|(MFI|Mean|Median|GeoMean|Event|颗粒数)'], 'Yes'),
                                        AnchorNameWrapper([['Grz', 'parent'], ['Grz','父群']], 'Yes'),
                                    ],
                                },
                          }
ASSAY_PARAMS = {'CellBiology': {"Screening": SCREENING_ASSAY_PARAMS}}




def getAssayParams(group:str, assayObj, assay)->list[AnchorNameWrapper]:
    group = group.split(':')
    res = []
    group_settings = ASSAY_PARAMS.copy()
    for g in group:
        group_settings = group_settings.get(g)
        if group_settings is None:
            raise NotImplementedError(f'getAssayParams: group {g} not in ASSAY_PARAMS!')
    assay_settings = group_settings.get(assay)
    if assay_settings is None:
        raise NotImplementedError(f'getAssayParams: assay {assay} not defined!')
    assay_obj_settings = assay_settings.get(assayObj)
    return assay_obj_settings



SCREENING_NORMALIZATION_METHODS = {'TCE':{'Fresh Pan T': {'CTG': 'Yes'}}}
SCREENING_NORMALIZATION_PARAMS = {
                                'pSTAT5':
                                    {
                                        'Activated PBMC': [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        'Fresh PBMC': [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        'Fresh Cyno PBMC': [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        'CMV stimulated PBMC': [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        'Fresh+Activated PBMC':[AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        "Activated Cyno PBMC": [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        "Activated B Cell": [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        "Activated Mouse Splenocyte": [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                    },
                                'pSTAT4':
                                    {
                                        'Activated PBMC': [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        'Fresh PBMC': [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        'CMV stimulated PBMC': [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        "Activated Cyno PBMC": [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        "Activated Mouse Splenocyte": [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                    },
                                'pSTAT3':
                                    {
                                        'Activated PBMC': [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        'Fresh PBMC': [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        'Fresh Cyno PBMC': [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        'CMV stimulated PBMC': [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        "Activated Cyno PBMC": [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        "Activated B Cell": [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        "Activated Mouse Splenocyte": [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                       },
                                'pSTAT1':
                                      {'Activated PBMC': [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                       'Fresh PBMC': [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                       'CMV stimulated PBMC': [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        "Activated Cyno PBMC": [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        "Activated Mouse Splenocyte": [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                       },
                                'pSMAD':
                                      {'Activated PBMC': [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                       'Fresh PBMC': [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                       'CMV stimulated PBMC': [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        "Activated Cyno PBMC": [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                       "Cell Line": [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                        "Activated Mouse Splenocyte": [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                       },
                                'Proliferation':
                                      {'Exhausted CD8': [AnchorNameWrapper([r'Fluorescence Top Reading'], 'Yes')],},
                                'iTreg':
                                      {'Fresh CD4': [AnchorNameWrapper([r'^(?!.*FOXP3\+/FOXP3\-)(Events)'], 'Yes')],},
                                'Grz B':
                                      {'Activated CD8': [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],
                                       'Fresh Pan T': [AnchorNameWrapper([r'(MFI|Mean|Median|GeoMean)'], 'Yes')],},
                            }

NORMALIZATION_METHODS = {'CellBiology': {"Screening": SCREENING_NORMALIZATION_METHODS}}
NORMALIZATION_PARAMS = {'CellBiology': {"Screening": SCREENING_NORMALIZATION_PARAMS}}

class FuseNormalizationMethods:
    def __init__(self, group, assay, assay_obj, note):
        pass

def fetchNormalizedData(standard_plate_df:pd.DataFrame, last_pos, last_neg, group, assay, assay_obj, note):
    def iterateKeys(last_obj, key):
        if last_obj == 0:
            return NORMALIZATION_METHODS.get(key)
        if last_obj is None:
            return generalNormalization
        if isinstance(last_obj, dict):
            return last_obj.get(key)
        if callable(last_obj):
            return last_obj

    group_list = group.split(':')+ [assay, assay_obj, note]
    method = 0
    for key in group_list:
        method = iterateKeys(method, key)
    params = []
    for key in group_list:
        if not params:
            params = NORMALIZATION_PARAMS.get(key)
        else:
            params = params.get(key)
        if isinstance(params, list):
            break
    if params is None or not params:
        raise NotImplementedError(f'fetchNormalizedData: group {group} or assay {assay} or assay_obj {assay_obj} or note {note} not in NORMALIZATION_PARAMS!')

    method:callable
    return method(standard_plate_df, last_pos, last_neg, params)



def generalNormalization(standard_plate_df:pd.DataFrame, last_pos, last_neg, normalization_params:list[AnchorNameWrapper]):
    col = standard_plate_df['data_col_name'].tolist()[0].split('|')[-1]
    if not any(x.simpleMatch(col) is not None for x in normalization_params):
        return standard_plate_df, None, None
    standard_plate_df = standard_plate_df.copy()
    cols = ['control_type','data_col_name', 'conc', 'plate', 'data', 'single_repeat','mapping_loc']
    assert all(x in standard_plate_df.columns for x in cols)
    # print(standard_plate_df['control_type'].tolist())
    if 'P' in standard_plate_df['control_type'].tolist():
        pos_df = standard_plate_df[standard_plate_df['control_type']=='P'].copy()
        pos_df = pos_df.sort_values(['conc'], ascending=False).reset_index(drop=True)
        pos_df['data'] = pd.to_numeric(pos_df['data'], errors='coerce')
        pos_df = pos_df.dropna(subset=['data'], axis=0).reset_index(drop=True)
        pos = pos_df.loc[(pos_df['control_type']=='P')&(pos_df['conc']==pos_df['conc'].max()), 'data'].mean()
    else:
        assert last_pos is not None
        pos = last_pos
    if 'N' in standard_plate_df['control_type'].tolist():
        neg = standard_plate_df.loc[(standard_plate_df['control_type']=='N'), 'data'].astype(float).mean()
    else:
        if 0.0 in standard_plate_df['conc'].tolist():
            neg = standard_plate_df.loc[(standard_plate_df['conc']==0.0), 'data'].astype(float).mean()
        else:
            assert last_neg is not None
            neg = last_neg
    def convertor(x):
        try:
            return round((float(x) - float(neg)) / (float(pos) - float(neg))*100,2)
        except Exception as e:
            print(x, neg, pos)
            return "/"
    # convertor = lambda x: round((float(x) - float(neg)) / (float(pos) - float(neg))*100,2)
    standard_plate_df['data'] = standard_plate_df['data'].map(convertor)
    return standard_plate_df, pos, neg


def itreg_multiplier(standard_plate_df: pd.DataFrame, last_pos, last_neg, normalization_params:list[AnchorNameWrapper]):
    pass
