package com.saas.docx;

import org.docx4j.Docx4J;
import org.docx4j.XmlUtils;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.docx4j.openpackaging.parts.Part;
import org.docx4j.openpackaging.parts.WordprocessingML.HeaderPart;
import org.docx4j.openpackaging.parts.WordprocessingML.FooterPart;
import org.docx4j.relationships.Relationship;
import org.docx4j.wml.Tbl;
import org.docx4j.wml.Tr;
import org.docx4j.wml.Tc;
import org.docx4j.wml.P;
import org.docx4j.wml.SdtBlock;
import org.docx4j.wml.ObjectFactory;

import java.io.File;
import java.util.List;

public class HollowCellHealer {
    private static int hollowCellsFixed = 0;

    public static void main(String[] args) {
        String inputPath = "test-document.docx";
        File inputFile = new File(inputPath);
        
        System.out.println(" 🩺  Starting Word-Safe Hollow Cell Healer...");
        
        try {
            WordprocessingMLPackage pkg = WordprocessingMLPackage.load(inputFile);
            
            // --- SURGERY: Heal Hollow Table Cells ---
            System.out.println(" 🔍  Scanning Main Document for Hollow Cells...");
            healHollowCells(pkg.getMainDocumentPart().getContent());
            
            System.out.println(" 🔍  Scanning Headers and Footers for Hollow Cells...");
            List<Relationship> rels = pkg.getMainDocumentPart().getRelationshipsPart().getRelationships().getRelationship();
            for (Relationship rel : rels) {
                if (rel.getType().contains("header") || rel.getType().contains("footer")) {
                    Part p = pkg.getMainDocumentPart().getRelationshipsPart().getPart(rel);
                    if (p instanceof HeaderPart) {
                        healHollowCells(((HeaderPart) p).getContent());
                    } else if (p instanceof FooterPart) {
                        healHollowCells(((FooterPart) p).getContent());
                    }
                }
            }
            
            if (hollowCellsFixed > 0) {
                // --- THE "UNREADABLE CONTENT" DEFENSES ---
                // 1. Reset ID Allocator to re-sync relationships
                try {
                    pkg.getMainDocumentPart().getRelationshipsPart().resetIdAllocator();
                    System.out.println(" 🛡️  Reset Relationship IDs to protect Word Schema.");
                } catch (Exception e) {}

                // 2. Save using the strict ZIP flag to prevent docx4j container corruption
                File output = new File("CELL-HEALED.docx");
                Docx4J.save(pkg, output, Docx4J.FLAG_SAVE_ZIP_FILE);
                
                System.out.println("\n 🎉  SUCCESS! Injected dummy paragraphs into " + hollowCellsFixed + " hollow cells.");
                System.out.println(" 👉  Test 'CELL-HEALED.docx' in Word first, then in the SaaS AppTest.");
            } else {
                System.out.println("\n ✅  No hollow cells found. The table structures are sound.");
            }
            
        } catch (Exception e) {
            System.err.println(" ❌  Healer Error: " + e.getMessage());
            e.printStackTrace();
        }
    }

    private static void healHollowCells(List<Object> content) {
        if (content == null) return;
        
        for (int i = 0; i < content.size(); i++) {
            Object obj = content.get(i);
            Object unwrapped = XmlUtils.unwrap(obj);
            
            if (unwrapped instanceof Tbl) {
                healHollowCells(((Tbl) unwrapped).getContent());
            } else if (unwrapped instanceof Tr) {
                healHollowCells(((Tr) unwrapped).getContent());
            } else if (unwrapped instanceof Tc) {
                Tc tc = (Tc) unwrapped;
                List<Object> cellContent = tc.getContent();
                
                // Word schema dictates a table cell MUST end with a Paragraph.
                boolean needsP = true;
                if (!cellContent.isEmpty()) {
                    Object last = XmlUtils.unwrap(cellContent.get(cellContent.size() - 1));
                    if (last instanceof P) {
                        needsP = false;
                    }
                }
                
                if (needsP) {
                    ObjectFactory factory = new ObjectFactory();
                    cellContent.add(factory.createP());
                    hollowCellsFixed++;
                }
                
                healHollowCells(cellContent);
            } else if (unwrapped instanceof SdtBlock) {
                if (((SdtBlock) unwrapped).getSdtContent() != null) {
                    healHollowCells(((SdtBlock) unwrapped).getSdtContent().getContent());
                }
            }
        }
    }
}