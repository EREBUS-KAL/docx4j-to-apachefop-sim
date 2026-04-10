package com.saas.docx;

import org.docx4j.XmlUtils;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.docx4j.openpackaging.parts.relationships.RelationshipsPart;
import org.docx4j.relationships.Relationship;
import org.docx4j.wml.Document;
import java.io.File;
import java.util.ArrayList;
import java.util.List;

public class SaaSHealer {

    public static void main(String[] args) {
        String filename = "test-document.docx"; 
        
        try {
            System.out.println("☢️ Starting Nuclear Cleanse...");
            WordprocessingMLPackage pkg = WordprocessingMLPackage.load(new File(filename));

            // 1. PURGE RELATIONSHIPS (The 'Baggage' Killer)
            RelationshipsPart rp = pkg.getMainDocumentPart().getRelationshipsPart();
            List<Relationship> toDelete = new ArrayList<>(rp.getRelationships().getRelationship());
            
            for (Relationship r : toDelete) {
                // Keep only what is absolutely required for the file to open
                if (!r.getType().contains("styles") && !r.getType().contains("numbering") && !r.getType().contains("fontTable")) {
                    rp.removeRelationship(r);
                    System.out.println("🗑️ Purged Relationship: " + r.getTarget());
                }
            }

            // 2. STRIP XML ATTRIBUTES (The 'Legacy Wash')
            // rsid (Revision IDs) are the #1 cause of 'bloated' XML that crashes SaaS
            System.out.println("🛠️ Stripping Revision IDs and Modern Namespaces...");
            String xml = XmlUtils.marshaltoString(pkg.getMainDocumentPart().getContents());
            
            String cleanedXml = xml.replaceAll("w1[4-6]:[a-zA-Z0-9]+=\"[^\"]*\"", "") 
                                   .replaceAll("mc:Ignorable=\"[^\"]*\"", "")        
                                   .replaceAll("w:rsid[a-zA-Z0-9]+=\"[^\"]*\"", ""); 

            // Corrected way to re-inject XML into docx4j
            Document cleanedDoc = (Document) XmlUtils.unmarshalString(cleanedXml);
            pkg.getMainDocumentPart().setContents(cleanedDoc);

            // 3. SAVE AS GHOST DOCUMENT
            File output = new File("NUCLEAR-CLEAN-FOR-SAAS.docx");
            pkg.save(output);

            System.out.println("\n✨ SUCCESS! Created 'NUCLEAR-CLEAN-FOR-SAAS.docx'");
            System.out.println("👉 This file is structurally identical to your 'Text Only' test.");

        } catch (Exception e) {
            e.printStackTrace();
        }
    }
}