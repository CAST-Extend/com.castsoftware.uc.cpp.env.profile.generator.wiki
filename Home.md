Welcome to the com.castsoftware.uc.cpp.env.profile.generator wiki!

>Warning: The Extension described in this document is delivered as-is. This Extension is made available by CAST User Community and governed by Open Source License. Please consider all necessary steps to validate and to test the Extension in your environment before using it in production.        
The extension is published under GNU LGPL v3 open source license

# Table of content
- [Introduction](#introduction)
- [In what situation should you install this extension?](#situation)
- [CAST AIP versions compatibility](#AIPcompatibility)
- [Supported DBMS servers](#SupportedDBMS)
- [Configuration instructions](#Configuration)
- [Operation instructions](#Operation)
   - [Source preparation and analysis configuration instructions](#preparation)
   - [Analysis processing](#Analysis)
   - [Checks to be performed upon analysis](#Checks)
- [What results can you expect?](#expect)
   - [List of quality rules](#rules)
- [Known issues](#KnownIssues)
- [Limitations and potential enhancements](#Limitations)
- [Release Notes](#RNs)

<a name="introduction"></a>
# Introduction 
This extension provides a tool to generate Env profile export file (*.aex) with the list of explict Macros (-D parameter of compiler command line) as well as Include path (-I parameter of the same).     


<a name="situation"></a>
# In what situation should you install this extension?    
* When your C/C++/Pro*C application is not built with MS Visual Studio, nor Cmake, nor with any project file format supported by a discoverer.     
Your are in case 5 described here : [5) Manually configure the analysis](https://doc.castsoftware.com/display/TECHNOS/C+and+Cpp+-+Packaging%2C+delivering+and+analyzing+your+source+code#CandCpp-Packaging,deliveringandanalyzingyoursourcecode-5)    
This tool will generate a C/C++ environement profile, thus discharging the AIA from the tedious task of manual definition of include paths and macros inside the CAST Management Studio.    

The pre-requisite is listed in Source code requirements :     

[C/C++ SCDI](https://doc.castsoftware.com/display/FBP/Source+Code+Delivery+Instructions#SourceCodeDeliveryInstructions-CC++) from Field Best Practices, reproduced hereafter:     

`**Build log files	   **`

Only in the case of non Microsoft compilers. The compiler log files will be easier to read to detect the macro used for compilation, as well as the include paths.     
  

<a name="AIPcompatibility"></a>
# CAST AIP versions compatibility

This extension is compatible with **all AIP versions from 8.3.3** and above.    
Indeed, the .aex format did not change since inception, in AIP 6.0.0, so it should work fine with earlier versions too.         

<a name="SupportedDBMS"></a>
# Supported DBMS servers

all flavors are supported.     


<a name="Configuration"></a>
# Configuration instructions

For version 1.2.0, the Office security update of July 2017 prevent the macro to work out-of-the-box.   
As described in tab 'Known limitations', the AIA must apply the workaround to edit the Registry and add key `ActivationFilterOverride to 1`.    
More details in the Excel tab.  

<a name="Operation"></a>
# Operation instructions

Drill down to folder **tools**, and open the Excel workbook.        
The instructions are documented in workbook itself.           
Quick steps are available in `Configuration` tab.     
Detailed steps for .aex importation in CMS are available in `Guidelines` tab.    

<a name="preparation"></a>
## Source preparation and analysis configuration instructions

not applicable     

<a name="Analysis"></a>
## Analysis processing

not applicable     


<a name="Checks"></a>
## Checks to be performed upon analysis

The C/C++ Analyzer log should be cleaner than witout macro nor include path.      
 

<a name="expect"></a>
# What results can you expect?

A cleaner analysis. Macro and include files are critial for C/C++ analysis.      


<a name="rules"></a>
## List of quality rules

none


<a name="KnownIssues"></a>
# Known issues

- Empty macro string --> bug. Generation will fail.    
- Empty include path string --> bug. Generation will fail.    
    

<a name="Limitations"></a>
# Limitations and potential enhancements

- size of cells are limited to 32K characters strings. This could prevent very large include path to be fit in the cell.      
Workaround: divite the huge string in 2 or 3 chunks shorter than the limit, and generate several env. profiles with different names.         

- some build logs have multiple -D and -I strings. So the manual work to extract them and copy in Excel cell can be tedious. A Python script has been developped to build the strings for the AIA.   This script should be bundled soon with the Excel tool.

- Furthermore, a single tool, all in Python, should merge the aforementionned Python Program and Excel macro (ported to Python) to achieve a single CLI tool.   

<a name="RNs"></a>
## Release Notes

## Version 1.0.0 Release Notes
* Initial creation, onsite at customer place    

## Version 1.1.0c Release Notes
* Last private version    
* Working fine on Windows 10...till July 2017 and a certain Security Update from MS...

## Version 1.2.0 Release Notes
* Short term fix for issue with Office Security update July 2017 : document and test the alternate workaround (Edit the Registry)    
* Initial publication on CAST Extend   

## Version 1.3.0 Release Notes (Future) 
* Complete fix for issue with Office Security update July 2017 : change `CreateObject(“Scriptlet.TypeLib”).Guid` to `CoCreateGuid(guid)`   





