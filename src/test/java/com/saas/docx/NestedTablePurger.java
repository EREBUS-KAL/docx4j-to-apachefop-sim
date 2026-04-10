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
import java.util.Iterator;
import java.util.List;

public class NestedTablePurger {
    private static int nestedTablesRemoved = 0;
    private static int hollowCellsFixed = 0;

    public static void main(String[] args) {
        String inputPath = "test-document.docx";
        File inputFile = new File(inputPath);
        
        System.out.println(" ☢️ Starting Nested Table Purger...");
        
        try {
            WordprocessingMLPackage pkg = WordprocessingMLPackage.load(inputFile);
            
            System.out.println(" 🔍 Scanning Main Document...");
            purgeNestedTables(pkg.getMainDocumentPart().getContent(), false);
            
            System.out.println(" 🔍 Scanning Headers and Footers...");
            List<Relationship> rels = pkg.getMainDocumentPart().getRelationshipsPart().getRelationships().getRelationship();
            for (Relationship rel : rels) {
                if (rel.getType().contains("header") || rel.getType().contains("footer")) {
                    Part p = pkg.getMainDocumentPart().getRelationshipsPart().getPart(rel);
                    if (p instanceof HeaderPart) {
                        purgeNestedTables(((HeaderPart) p).getContent(), false);
                    } else if (p instanceof FooterPart) {
                        purgeNestedTables(((FooterPart) p).getContent(), false);
                    }
                }
            }
            
            if (nestedTablesRemoved > 0) {
                // --- THE "WORD-SAFE" SAVE DEFENSES ---
                try {
                    pkg.getMainDocumentPart().getRelationshipsPart().resetIdAllocator();
                } catch (Exception e) {}

                File output = new File("PURGED-SAAS.docx");
                Docx4J.save(pkg, output, Docx4J.FLAG_SAVE_ZIP_FILE);
                
                System.out.println("\n 🎉 SUCCESS! Deleted " + nestedTablesRemoved + " nested tables.");
                System.out.println(" 🩹 Also fixed " + hollowCellsFixed + " resulting hollow cells.");
                System.out.println(" 👉 Push 'PURGED-SAAS.docx' through your AppTest simulator to verify.");
            } else {
                System.out.println("\n ✅ No nested tables found. Document is structurally clean.");
            }
            
        } catch (Exception e) {
            System.err.println(" ❌ Error: " + e.getMessage());
            e.printStackTrace();
        }
    }

    // Recursively dives into the JAXB tree. The 'isInsideCell' flag tells it when to kill a table.
    private static void purgeNestedTables(List<Object> content, boolean isInsideCell) {
        if (content == null) return;
        
        Iterator<Object> it = content.iterator();
        while (it.hasNext()) {
            Object obj = it.next();
            Object unwrapped = XmlUtils.unwrap(obj);
            
            if (unwrapped instanceof Tbl) {
                if (isInsideCell) {
                    // It is a table inside a cell! Delete it completely.
                    it.remove();
                    nestedTablesRemoved++;
                } else {
                    // It is a top-level table. Safely traverse its rows.
                    purgeNestedTables(((Tbl) unwrapped).getContent(), false);
                }
            } else if (unwrapped instanceof Tr) {
                purgeNestedTables(((Tr) unwrapped).getContent(), false);
            } else if (unwrapped instanceof Tc) {
                Tc tc = (Tc) unwrapped;
                List<Object> cellContent = tc.getContent();
                
                // Dive into the cell. Everything found inside this loop is flagged as 'isInsideCell = true'
                purgeNestedTables(cellContent, true);
                
                // CRITICAL FOP FIX: Because we may have just deleted the only table inside this cell,
                // we must guarantee it is not left "hollow" (which crashes Apache FOP layout).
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
            } else if (unwrapped instanceof SdtBlock) {
                if (((SdtBlock) unwrapped).getSdtContent() != null) {
                    // Content controls inherit the 'isInsideCell' status of their parent
                    purgeNestedTables(((SdtBlock) unwrapped).getSdtContent().getContent(), isInsideCell);
                }
            }
        }
    }
}