package com.saas.docx;

import org.apache.fop.apps.FopFactory;
import org.apache.fop.apps.FopFactoryBuilder;
import org.docx4j.Docx4J;
import org.docx4j.convert.out.FOSettings;
import org.docx4j.convert.out.fo.renderers.FORendererApacheFOP;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.docx4j.fonts.IdentityPlusMapper;
import org.docx4j.fonts.Mapper;
import org.docx4j.fonts.PhysicalFonts;

import java.io.File;
import java.io.FileOutputStream;
import java.io.PrintWriter;
import java.net.URI;
import java.net.URL;

public class AppTest {

    public static void main(String[] args) {
        String inputPath;
        
        // 👉 IDE Fallback: Use test-document.docx if no args are passed (Run button)
        if (args == null || args.length == 0 || args[0].trim().isEmpty()) {
            System.out.println("🚀 IDE MODE: Defaulting to 'test-document.docx'...");
            inputPath = "test-document.docx";
        } else {
            inputPath = args[0];
        }

        File inputFile = new File(inputPath);
        String outputPdfPath = inputFile.getAbsolutePath().replaceFirst("(?i)\\.docx$", "_Simulated.pdf");

        try (PrintWriter log = new PrintWriter(new FileOutputStream("STRICT-SAAS-LOG.txt"))) {
            if (!inputFile.exists()) {
                System.out.println("❌ ERROR: File not found: " + inputFile.getAbsolutePath());
                System.out.println("💡 Place 'test-document.docx' in the project root for IDE testing.");
                return;
            }

            System.out.println("📄 Loading: " + inputFile.getName());
            WordprocessingMLPackage pkg = WordprocessingMLPackage.load(inputFile);
            
            // 👉 BUNDLED FONT LOGIC (URI Fix Integrated)
            System.out.println("🔤 Loading Bundled Fonts from Resources...");
            Mapper fontMapper = new IdentityPlusMapper();
            
            String[] fontFiles = {"arial.ttf", "calibri.ttf", "times.ttf"};
            for (String f : fontFiles) {
                URL fontUrl = AppTest.class.getResource("/fonts/" + f);
                if (fontUrl != null) {
                    try {
                        // Corrected: Convert URL to URI for addPhysicalFont
                        PhysicalFonts.addPhysicalFont(fontUrl.toURI());
                        System.out.println("   + Successfully mapped: " + f);
                    } catch (Exception e) {
                        System.err.println("   ! URI Conversion failed for: " + f);
                    }
                } else {
                    System.err.println("   ! Font not found in /src/main/resources/fonts/: " + f);
                }
            }
            
            pkg.setFontMapper(fontMapper);

            // 1. Setup the FOP Factory
            URI baseUri = new File(".").toURI();
            FopFactory fopFactory = new FopFactoryBuilder(baseUri).build();

            // 2. Setup Conversion Settings
            FOSettings foSettings = Docx4J.createFOSettings();
            foSettings.setOpcPackage(pkg); // Fixes deprecation warning
            foSettings.setApacheFopMime("application/pdf");
            
            // Helpful for debugging layout issues
            foSettings.setFoDumpFile(new File("TREASURE-MAP.fo")); 
            
            // 3. Initialize the User Agent
            FORendererApacheFOP.getFOUserAgent(foSettings, fopFactory);
            System.out.println("⚙️ Firing up Apache FOP Engine...");
            
            // 4. Generate PDF
            File pdfOutput = new File(outputPdfPath);
            try (FileOutputStream fos = new FileOutputStream(pdfOutput)) {
                Docx4J.toFO(foSettings, fos, Docx4J.FLAG_EXPORT_PREFER_XSL);
                System.out.println("✅ SUCCESS! PDF created: " + pdfOutput.getName());
            }

        } catch (Exception e) {
            System.err.println("🔥 SIMULATION CRASHED!");
            try (PrintWriter errLog = new PrintWriter(new FileOutputStream("SAAS-CRASH-TRACE.txt"))) {
                e.printStackTrace(errLog);
                System.out.println("Check SAAS-CRASH-TRACE.txt for the root cause.");
            } catch (Exception fatal) {
                fatal.printStackTrace();
            }
        }
    }
}