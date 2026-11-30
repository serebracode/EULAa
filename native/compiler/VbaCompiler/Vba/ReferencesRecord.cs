// Copyright 2022 Cisco Systems, Inc.
// Licensed under MIT-style license (see LICENSE.txt file).

namespace vbamc.Vba
{
    public class ReferencesRecord
    {
        public void WriteTo(BinaryWriter writer)
        {
            var stdole = new ReferenceRegisteredRecord
            {
                ReferenceName = "stdole",
                Libid = @"*\H{00020430-0000-0000-C000-000000000046}#2.0#0#/Applications/Microsoft Word.app/Contents/Frameworks/OLEAutomation.framework/Versions/A/Resources/stdole2.tlb#OLE Automation"
            };

            var office = new ReferenceRegisteredRecord
            {
                ReferenceName = "Office",
                Libid = @"*\H{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.8#0#/Applications/Microsoft Word.app/Contents/SharedSupport/Type Libraries/mso.tlb#Microsoft Office 16.0 Object Library"
            };

            // MS-OVBA 2.1.1.8: H identifies Macintosh paths; G identifies Windows paths.
            // PROJECTREFERENCES record
            stdole.WriteTo(writer);

            office.WriteTo(writer);
            var word = new ReferenceRegisteredRecord
            {
                ReferenceName = "Word",
                Libid = @"*\H{00020905-0000-0000-C000-000000000046}#8.7#0#/Applications/Microsoft Word.app/Contents/SharedSupport/Type Libraries/Microsoft Word.tlb#Microsoft Word 16.0 Object Library"
            };
            word.WriteTo(writer);
        }
    }
}
