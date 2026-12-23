// Two invented versions of a short lease, for the "Try a sample" button.
export const sampleA = `Lease of the garden flat
This agreement is made between Harbour Lettings (the Landlord) and the Tenant named below.
1. Term
The lease runs for 12 months from 1 March 2027. It ends without notice unless both parties agree to renew it in writing.
2. Rent
The rent is £1,250 per month, payable in advance on the first day of each month. A late payment fee of £25 applies after seven days.
The Tenant pays for electricity, gas, water and internet service.
3. Deposit
The Tenant pays a deposit of £1,875 before moving in. The Landlord will return it within 14 days of the end of the lease, less the cost of any damage beyond normal wear.
4. Care of the property
The Tenant must keep the garden tidy and recieve written permission before painting any wall.
Smoking is not allowed anywhere in the building.
The Landlord may enter to make repairs after giving 24 hours' notice.
5. Pets
Pets are allowed only with the Landlord's written consent.
`;
export const sampleB = `Lease of the garden flat
This agreement is made between Harbour Lettings (the Landlord) and the tenant named below.
1. Term
The lease runs for 12 months from 1 March 2027. It ends without notice unless both parties agree to renew it in writing.
2. Rent
The rent is £1,520 per month, payable in advance on the first day of each month. A late payment fee of £25 applies after seven days.
The Tenant pays for electricity, gas and internet service.
3. Deposit
The Tenant pays a deposit of £1,875 before moving in. The Landlord will return it within 14 days of the end of the lease, less the cost of any damage beyond normal wear.
4. Care of the property
Smoking is not allowed anywhere in the building.
The Tenant must keep the garden tidy and receive written permission before painting any wall.
The Landlord may enter to make repairs after giving 24 hours' notice, except in an emergency.
5. Pets
Pets are allowed only with the Landlord's  written consent.
`;

// An invented Word file with tracked changes and comments, for the sample of "Find edits".
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"', BY = 'w:author="Editor" w:date="2027-02-01T10:00:00Z"';
const t = s => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`;
const add = s => `<w:ins w:id="90" ${BY}>${t(s)}</w:ins>`, cut = s => `<w:del w:id="91" ${BY}><w:r><w:delText xml:space="preserve">${s}</w:delText></w:r></w:del>`;
const noted = (id, s) => `<w:commentRangeStart w:id="${id}"/>${s}<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
const comment = (id, s) => `<w:comment w:id="${id}" w:initials="E" ${BY}><w:p>${t(s)}</w:p></w:comment>`;
export function sampleMarked() {
  const paragraphs = [
    cut("Notes and news from the ") + t("Garden club") + add(" newsletter"),
    t("The club meets on the first Monday of each month in") + add(" the") + t(" village hall."),
    t("Members who ") + cut("recieve") + add("receive") + t(" the newsletter by post pay ") + noted(0, t("£12 a year")) + t("."),
    t("The plant sale") + cut(", which was first held in 2009 and has grown every year since,") + t(" takes place on 8 May."),
    t("Please bring ") + noted(1, t("pots,  trays")) + t(" and labels."),
  ];
  const zip = new JSZip(), xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  zip.file("_rels/.rels", `${xml}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file("word/_rels/document.xml.rels", `${xml}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/comments" Target="comments.xml"/></Relationships>`);
  zip.file("word/comments.xml", `${xml}<w:comments ${W}>${comment(0, "Last year’s report says £15. Which is right?")}${comment(1, "There are two spaces here.")}</w:comments>`);
  zip.file("word/document.xml", `${xml}<w:document ${W}><w:body>${paragraphs.map(p => `<w:p>${p}</w:p>`).join("")}</w:body></w:document>`);
  return zip.generateAsync({ type: "blob" });
}
