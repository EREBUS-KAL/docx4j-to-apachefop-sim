package com;

import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.docx4j.openpackaging.parts.WordprocessingML.NumberingDefinitionsPart;
import org.docx4j.wml.Numbering;
import org.docx4j.wml.Numbering.AbstractNum;
import org.docx4j.wml.Numbering.Num;
import org.docx4j.wml.Lvl;

import java.io.File;
import java.math.BigInteger;
import java.util.HashSet;
import java.util.Set;

public class TemplateSwapper {

    public static void main(String[] args) {
        String inputPath = "test-document.docx"; // Your original, failing file
        
        try {
            System.out.println("🔄 Starting Template Swapper...");
            WordprocessingMLPackage pkg = WordprocessingMLPackage.load(new File(inputPath));
            
            NumberingDefinitionsPart ndp = pkg.getMainDocumentPart().getNumberingDefinitionsPart();
            
            if (ndp == null || ndp.getContents() == null) {
                System.out.println("✅ No numbering found. File is safe.");
                return;
            }

            Numbering numbering = ndp.getContents();
            Set<BigInteger> corruptedIds = new HashSet<>();
            BigInteger healthyFallbackId = null;

            // 1. Audit all list templates (AbstractNum)
            for (AbstractNum absNum : numbering.getAbstractNum()) {
                boolean hasLevelZero = false;
                for (Lvl lvl : absNum.getLvl()) {
                    if (lvl.getIlvl() != null && lvl.getIlvl().compareTo(BigInteger.ZERO) == 0) {
                        hasLevelZero = true;
                        break;
                    }
                }
                
                if (hasLevelZero) {
                    // Save the first healthy list we find to use as our "Donor"
                    if (healthyFallbackId == null) {
                        healthyFallbackId = absNum.getAbstractNumId();
                    }
                } else {
                    // Catalog the broken ones
                    corruptedIds.add(absNum.getAbstractNumId());
                }
            }

            if (corruptedIds.isEmpty()) {
                System.out.println("✅ No corrupted lists found.");
                return;
            }

            if (healthyFallbackId == null) {
                System.out.println("❌ CRITICAL: No healthy list templates exist in this document to use as a fallback!");
                return;
            }

            System.out.println("🛡️ Found Healthy Fallback Template: ID " + healthyFallbackId);
            int swappedCount = 0;

            // 2. Reroute the pointers
            for (Num num : numbering.getNum()) {
                if (num.getAbstractNumId() != null && corruptedIds.contains(num.getAbstractNumId().getVal())) {
                    System.out.println("   -> Rerouting Document List ID " + num.getNumId() + " to Healthy Template " + healthyFallbackId);
                    
                    // This is the magic. We just change the pointer.
                    num.getAbstractNumId().setVal(healthyFallbackId);
                    swappedCount++;
                }
            }

            // 3. Save and export
            if (swappedCount > 0) {
                File output = new File("SWAPPED-HEALED-SAAS.docx");
                pkg.save(output);
                System.out.println("\n✨ SUCCESS! Rerouted " + swappedCount + " broken list pointers.");
                System.out.println("👉 Upload 'SWAPPED-HEALED-SAAS.docx' to the SaaS.");
            } else {
                System.out.println("\n✅ Poisoned templates exist, but are not assigned to any text.");
            }

        } catch (Exception e) {
            System.err.println("❌ Swapping failed: " + e.getMessage());
            e.printStackTrace();
        }
    }
}