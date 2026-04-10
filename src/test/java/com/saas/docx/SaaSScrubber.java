package com.saas.docx;

import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.docx4j.openpackaging.io3.Load3;
import org.docx4j.openpackaging.io3.stores.ZipPartStore;
import org.docx4j.openpackaging.parts.Part;
import org.docx4j.openpackaging.parts.JaxbXmlPart;
import org.docx4j.openpackaging.parts.PartName;

import java.io.File;
import java.util.Map;

public class SaaSScrubber {

    public static void main(String[] args) {
        System.setProperty("org.slf4j.simpleLogger.defaultLogLevel", "warn");
        File inputFile = new File("test-document.docx");
        String outputFileName = "SAAS-CLEANED-DOCUMENT.docx";

        System.out.println("\n" + "=".repeat(70));
        System.out.println("🧼 SAAS NAMESPACE SCRUBBER (Visual Layout Only)");
        System.out.println("=".repeat(70));

        try {
            WordprocessingMLPackage pkg = (WordprocessingMLPackage) new Load3(new ZipPartStore(inputFile)).get();

            System.out.println("🧹 Scrubbing w16 namespaces from visual XML parts...");

            // Iterate through every part in the document
            for (Map.Entry<PartName, Part> entry : pkg.getParts().getParts().entrySet()) {
                Part part = entry.getValue();
                String partName = entry.getKey().getName();

                // SKIP the hidden data parts that cause docx4j JAXB save crashes
                if (partName.contains("/customXml/") || partName.contains("/docProps/") || partName.contains("/theme/")) {
                    continue;
                }

                if (part instanceof JaxbXmlPart) {
                    try {
                        JaxbXmlPart<?> xmlPart = (JaxbXmlPart<?>) part;
                        String xml = xmlPart.getXML();

                        // If the XML contains the poison, we string-replace it out of existence
                        if (xml.contains("w16sdtfl") || xml.contains("w16du") || xml.contains("w16se")) {
                            
                            // 1. Remove the namespace declarations from the root tag
                            xml = xml.replaceAll("xmlns:w16sdtfl=\"[^\"]+\"", "");
                            xml = xml.replaceAll("xmlns:w16du=\"[^\"]+\"", "");
                            xml = xml.replaceAll("xmlns:w16se=\"[^\"]+\"", "");
                            
                            // 2. Remove the actual element tags (but keep the content inside them)
                            xml = xml.replaceAll("<w16sdtfl:[^>]+>", "");
                            xml = xml.replaceAll("</w16sdtfl:[^>]+>", "");
                            
                            xml = xml.replaceAll("<w16du:[^>]+>", "");
                            xml = xml.replaceAll("</w16du:[^>]+>", "");

                            xml = xml.replaceAll("<w16se:[^>]+>", "");
                            xml = xml.replaceAll("</w16se:[^>]+>", "");

                            // Set the scrubbed XML back into the part
                            xmlPart.unmarshal(new java.io.ByteArrayInputStream(xml.getBytes("UTF-8")));
                            System.out.println("   ✅ Scrubbed: " + partName);
                        }
                    } catch (Exception e) {
                        System.err.println("   ⚠️ Skipped " + partName + " due to parse error.");
                    }
                }
            }

            // Save the newly cleaned document
            File outputFile = new File(outputFileName);
            pkg.save(outputFile);
            
            System.out.println("\n🎉 SUCCESS: Saved cleaned document as -> " + outputFileName);
            System.out.println("   -> Upload this document to your SaaS immediately to test.");

        } catch (Exception e) {
            System.err.println("❗ Critical Error: " + e.getMessage());
        }
    }
}