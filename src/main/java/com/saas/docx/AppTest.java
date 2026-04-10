package com.saas.docx;

import org.apache.fop.apps.FopFactory;
import org.apache.fop.apps.FopFactoryBuilder;
import org.docx4j.Docx4J;
import org.docx4j.XmlUtils;
import org.docx4j.convert.out.FOSettings;
import org.docx4j.convert.out.fo.renderers.FORendererApacheFOP;
import org.docx4j.finders.ClassFinder;
import org.docx4j.TraversalUtil;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.docx4j.fonts.IdentityPlusMapper;
import org.docx4j.fonts.Mapper;
import org.docx4j.fonts.PhysicalFonts;
import org.docx4j.wml.SdtElement;
import org.docx4j.wml.Text;

import java.io.File;
import java.io.FileOutputStream;
import java.io.PrintWriter;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

public class AppTest {
    public static void main(String[] args) {
        // 1. SAFE DRAG AND DROP PATHING
        if (args == null || args.length == 0 || args[0].trim().isEmpty()) {
            System.out.println("❌ ERROR: No document detected.");
            System.out.println("💡 HOW TO USE: Drag-and-drop your .docx file directly onto the executable.");
            System.out.println("\nPress Enter to close...");
            try { System.in.read(); } catch (Exception e) {}
            return;
        }

        // Trust the native Windows drag-and-drop path
        String inputPath = args[0];
        File inputFile = new File(inputPath).getAbsoluteFile();
        File parentFolder = inputFile.getParentFile();
        
        if (!inputFile.exists()) {
            System.out.println("❌ ERROR: File not found at path: " + inputFile.getAbsolutePath());
            System.out.println("\nPress Enter to close...");
            try { System.in.read(); } catch (Exception e) {}
            return;
        }

        String absolutePath = inputFile.getAbsolutePath();
        String outputPath = absolutePath.substring(0, absolutePath.lastIndexOf(".")) + "_Simulated.pdf";
        
        // Output files drop right next to the .docx
        File logFile = new File(parentFolder, "STRICT-SAAS-LOG.txt");
        File foDumpFile = new File(parentFolder, "TREASURE-MAP.fo");

        // 2. LOAD ALL MOCK DATA INTO MEMORY
        Map<String, String> mockData = new HashMap<>();
        mockData.put("OFFER_DATE", "October 1, 2026");
        mockData.put("START_DATE", "November 1, 2026");
        mockData.put("PROBATION_DATE", "May 1, 2027");
        mockData.put("END_DATE", "November 1, 2028");
        mockData.put("FIRST_NAME", "Bruce");
        mockData.put("LAST_NAME", "Wayne");
        mockData.put("NATIVE_NAME", "Batman");
        mockData.put("PERSONAL_EMAIL", "bwayne@wayneenterprises.com");
        mockData.put("PERSONAL_MOBILE", "555-0199");
        mockData.put("ADDRESS_STREET_1", "1007 Mountain Drive");
        mockData.put("ADDRESS_STREET_2", "Suite 100");
        mockData.put("ADDRESS_SUBURB", "Gotham Heights");
        mockData.put("ADDRESS_CITY", "Gotham");
        mockData.put("ADDRESS_STATE", "NJ");
        mockData.put("ADDRESS_STATE_NAME", "New Jersey");
        mockData.put("ADDRESS_POSTCODE", "07020");
        mockData.put("VACANCY_NAME", "CEO Replacement");
        mockData.put("VACANCY_DESCRIPTION", "Leading the global conglomerate.");
        mockData.put("POSITION_NAME", "Chief Executive Officer");
        mockData.put("MANAGER_NAME", "Lucius Fox");
        mockData.put("MANAGER_FIRST_NAME", "Lucius");
        mockData.put("MANAGER_LAST_NAME", "Fox");
        mockData.put("MANAGER_POSITION_NAME", "Chairman of the Board");
        mockData.put("LOCATION_NAME", "Gotham Tower");
        mockData.put("COMPANY_NAME", "Wayne Enterprises");
        mockData.put("ORGUNIT_NAME", "Executive Board");
        mockData.put("WORK_TYPE", "Corporate");
        mockData.put("EMPLOYMENT_TYPE", "Full-Time");
        mockData.put("JOB_CLASS", "Executive");
        mockData.put("EMPLOYMENT_AWARD", "Executive Contract");
        mockData.put("AWARD", "EXEC-01");
        mockData.put("CURRENCY", "USD");
        mockData.put("SALARY", "1500000");
        mockData.put("SALARYSTRING", "$1,500,000");
        mockData.put("SALARYSTRING00", "$1,500,000.00");
        mockData.put("PACKAGE", "2000000");
        mockData.put("PACKAGESTRING00", "$2,000,000.00");
        mockData.put("GRADE_ID", "C-Suite");
        mockData.put("PAY_GRADE", "Level 1");
        mockData.put("PENSION", "150000");
        mockData.put("PENSIONSTRING00", "$150,000.00");
        mockData.put("RATE", "721");
        mockData.put("RATESTRING00", "$721.15");
        mockData.put("WORK_HOURS", "38");
        mockData.put("WORK_PERIOD", "Weekly");
        mockData.put("WORK_GROUP", "Management");
        mockData.put("HOLIDAY_GROUP", "Standard US");
        mockData.put("EFFECTIVE_DATE", "October 15, 2026");
        mockData.put("CHANGE_REASON", "Annual Executive Promotion");
        mockData.put("OLD_POSITION_NAME", "Executive Vice President");
        mockData.put("OLD_LOCATION_NAME", "Wayne R&D Facility");
        mockData.put("OLD_MANAGER_NAME", "Thomas Wayne");
        mockData.put("OLDSALARYSTRING00", "$1,200,000.00");
        mockData.put("INCREASE_AMOUNT00", "$300,000.00");
        mockData.put("WORKSTATUS", "Approved");
        mockData.put("WORKFLOWID", "WF-998877");
        mockData.put("SUBMITUSERNAME", "lfox_admin");

        // 3. PROCESSING & LOGGING
        try (PrintWriter log = new PrintWriter(new FileOutputStream(logFile, false))) {
            System.out.println("📄 Loading: " + inputFile.getName());
            log.println("Processing file: " + absolutePath);

            WordprocessingMLPackage pkg = WordprocessingMLPackage.load(inputFile);

            // 4. MAPPING LOGIC
            List<Object> sdts = pkg.getMainDocumentPart().getJAXBNodesViaXPath("//w:sdt", false);
            System.out.println("💉 Injecting " + mockData.size() + " fields...");
            
            for (Object obj : sdts) {
                Object unwrapped = XmlUtils.unwrap(obj);
                if (unwrapped instanceof SdtElement) {
                    SdtElement sdt = (SdtElement) unwrapped;
                    if (sdt.getSdtPr() != null && sdt.getSdtPr().getTag() != null) {
                        String tagVal = sdt.getSdtPr().getTag().getVal();
                        
                        if (mockData.containsKey(tagVal)) {
                            ClassFinder finder = new ClassFinder(Text.class);
                            new TraversalUtil(sdt.getSdtContent(), finder);
                            
                            if (!finder.results.isEmpty()) {
                                ((Text) finder.results.get(0)).setValue(mockData.get(tagVal));
                                for (int i = 1; i < finder.results.size(); i++) {
                                    ((Text) finder.results.get(i)).setValue("");
                                }
                                System.out.println("   ✅ Mapped: " + tagVal);
                                log.println("SUCCESS: [" + tagVal + "] -> " + mockData.get(tagVal));
                            }
                        }
                    }
                }
            }

            // 5. SETUP FOP ENGINE & CONVERSION
            System.out.println("🔤 Registering Hardcoded Fonts & FOP Engine...");
            log.println("Registering Hardcoded Fonts & FOP Engine...");
            
            // BULLETPROOF PATHING: Find the private 'app' folder where this JAR is running
            File jarFile = new File(AppTest.class.getProtectionDomain().getCodeSource().getLocation().toURI());
            File appFolder = jarFile.getParentFile(); 
            File fontDir = new File(appFolder, "fonts");
            
            // Load ONLY our hardcoded fonts (Ignores the OS entirely)
            if (fontDir.exists() && fontDir.isDirectory()) {
                File[] fontFiles = fontDir.listFiles((dir, name) -> name.toLowerCase().endsWith(".ttf"));
                if (fontFiles != null) {
                    for (File fontFile : fontFiles) {
                        try {
                            // THE FIX: Using .toURI() instead of .toURL()
                            PhysicalFonts.addPhysicalFont(fontFile.toURI());
                            log.println("✅ Loaded bundled font: " + fontFile.getName());
                        } catch (Exception e) {
                            log.println("⚠️ Failed to load font: " + fontFile.getName());
                        }
                    }
                }
            } else {
                System.out.println("⚠️ WARNING: Hardcoded 'fonts' folder not found!");
                log.println("WARNING: fonts folder missing at " + fontDir.getAbsolutePath());
            }

            Mapper fontMapper = new IdentityPlusMapper();
            pkg.setFontMapper(fontMapper);

            // Setup output and Engine
            FOSettings foSettings = Docx4J.createFOSettings();
            foSettings.setOpcPackage(pkg);
            foSettings.setApacheFopMime("application/pdf");
            foSettings.setFoDumpFile(foDumpFile); 
            
            // Build the engine with our injected fonts and anchor it safely
            FopFactoryBuilder builder = FORendererApacheFOP.getFopFactoryBuilder(foSettings);
            builder.setBaseURI(parentFolder.toURI());
            
            FopFactory fopFactory = builder.build();
            FORendererApacheFOP.getFOUserAgent(foSettings, fopFactory);
            
            System.out.println("⚙️ Converting to PDF...");
            log.println("Converting to PDF...");
            
            try (FileOutputStream fos = new FileOutputStream(new File(outputPath))) {
                Docx4J.toFO(foSettings, fos, Docx4J.FLAG_EXPORT_PREFER_XSL);
                System.out.println("🎉 DONE! Created: " + outputPath);
                log.println("🎉 DONE! Created: " + outputPath);
            }

        } catch (Exception e) {
            System.err.println("🔥 CRITICAL ERROR");
            e.printStackTrace();
        }

        System.out.println("\nPress Enter to exit...");
        try { System.in.read(); } catch (Exception e) {}
    }
}