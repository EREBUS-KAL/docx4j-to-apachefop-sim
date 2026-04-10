package com.saas.docx;

import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.docx4j.openpackaging.io3.Load3;
import org.docx4j.openpackaging.io3.stores.ZipPartStore;
import org.docx4j.openpackaging.parts.Part;
import org.docx4j.openpackaging.parts.JaxbXmlPart;
import org.docx4j.openpackaging.parts.PartName;

import java.io.File;
import java.util.Map;

public class SdtHunter {

    public static void main(String[] args) {
        // Silence noise
        System.setProperty("org.slf4j.simpleLogger.defaultLogLevel", "warn");
        File inputFile = new File("test-document.docx");

        System.out.println("\n" + "=".repeat(75));
        System.out.println("🎯 HOLISTIC BRUTE-FORCE SDT HUNTER (Scans the ENTIRE document)");
        System.out.println("=".repeat(75));

        try {
            WordprocessingMLPackage pkg = (WordprocessingMLPackage) new Load3(new ZipPartStore(inputFile)).get();

            boolean foundAnyPoison = false;
            System.out.println("🔍 Ripping open DOCX and scanning all internal XML parts...\n");

            // Loop through EVERY single file hidden inside the DOCX zip structure
            for (Map.Entry<PartName, Part> entry : pkg.getParts().getParts().entrySet()) {
                Part part = entry.getValue();
                String partName = entry.getKey().getName();

                // We only care about XML parts (this catches body, all headers, footers, etc.)
                if (part instanceof JaxbXmlPart) {
                    try {
                        // BRUTE FORCE: Grab the raw, unparsed XML string
                        String rawXml = ((JaxbXmlPart<?>) part).getXML();
                        
                        // Check for the known SaaS killers
                        if (rawXml.contains("w16sdtfl") || rawXml.contains("w16du") || rawXml.contains("w15")) {
                            foundAnyPoison = true;
                            System.err.println("⚠️ POISON DETECTED IN: " + partName);
                            
                            // Give clues on what the user should look for in Word
                            if (rawXml.contains("w16du")) {
                                System.err.println("   -> Poison Type: w16du (Usually a Date Picker)");
                            } else {
                                System.err.println("   -> Poison Type: w16sdtfl (Modern Format/Checkbox)");
                            }
                            
                            // Give clues on where it is hiding
                            if (rawXml.contains("w:sdtRow")) {
                                System.err.println("   -> Location Clue: It is wrapping an entire TABLE ROW.");
                            } else if (rawXml.contains("w:sdtCell")) {
                                System.err.println("   -> Location Clue: It is wrapping a TABLE CELL.");
                            } else {
                                System.err.println("   -> Location Clue: Standard Text/Paragraph Control.");
                            }
                            System.out.println("---------------------------------------------------------");
                        }
                    } catch (Exception e) {
                        // Skip parts that can't be read directly as string (like images)
                    }
                }
            }

            if (!foundAnyPoison) {
                System.out.println("✅ Document is 100% clean. No Word 2016+ metadata found anywhere.");
            } else {
                System.err.println("\n🛑 Action Required: Open Word and remove the Content Controls from the parts listed above.");
            }

        } catch (Exception e) {
            System.err.println("❗ Error reading document: " + e.getMessage());
        }
    }
}