// Copyright 2022 Cisco Systems, Inc.
// Licensed under MIT-style license (see LICENSE.txt file).

namespace vbamc.Vba
{
    public class ReferencesRecord
    {
        public void WriteTo(BinaryWriter writer, bool hasForms = false)
        {
            // Match the references written by Word for Mac itself, not raw TLB headers.
            // Word/VBA are host-provided; no explicit Word/stdole registered references.
            var normal = new ReferenceProjectRecord
            {
                ReferenceName = "Normal",
                LibidAbsolute = @"*\DNormal",
                LibidRelative = @"*\DNormal",
                MajorVersion = 0x6D321524,
                MinorVersion = 4
            };
            normal.WriteTo(writer);
            var office = new ReferenceRegisteredRecord
            {
                ReferenceName = "Office",
                Libid = @"*\H{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#mso.tlb#Microsoft Office 16.0 Object Library"
            };
            office.WriteTo(writer);
            if (hasForms) new FormsReferenceRecord().WriteTo(writer);
        }
    }
}
