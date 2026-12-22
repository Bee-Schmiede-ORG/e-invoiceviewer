using System;
using System.Globalization;
using System.IO;
using System.Text;

namespace EInvoiceViewer.OutlookClassic {
    /// <summary>
    /// Provides 100% synthetic, fictive German EN-16931 sample invoices for local testing
    /// and demonstration, plus collision-safe export to a local folder.
    /// </summary>
    internal static class SampleInvoices {
        internal const string UblFileName = "Beispiel_XRechnung_UBL_RE-2026-MUSTER-01.xml";
        internal const string CiiFileName = "Beispiel_ZUGFeRD_CII_RE-2026-MUSTER-02.xml";

        internal const string SampleUblXml =
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n" +
            "<ubl:Invoice xmlns:ubl=\"urn:oasis:names:specification:ubl:schema:xsd:Invoice-2\"\n" +
            "             xmlns:cac=\"urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2\"\n" +
            "             xmlns:cbc=\"urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2\">\n" +
            "  <cbc:CustomizationID>urn:cen.eu:en16931:2017#compliant#urn:xeinkauf.de:kosit:xrechnung_3.0</cbc:CustomizationID>\n" +
            "  <cbc:ProfileID>urn:fdc:peppol.eu:2017:poacc:billing:01:1.0</cbc:ProfileID>\n" +
            "  <cbc:ID>RE-2026-MUSTER-01</cbc:ID>\n" +
            "  <cbc:IssueDate>2026-04-15</cbc:IssueDate>\n" +
            "  <cbc:DueDate>2026-05-15</cbc:DueDate>\n" +
            "  <cbc:InvoiceTypeCode>380</cbc:InvoiceTypeCode>\n" +
            "  <cbc:Note>Synthetische Beispielrechnung (XRechnung UBL 3.0) ohne echte Geschäftsdaten.</cbc:Note>\n" +
            "  <cbc:DocumentCurrencyCode>EUR</cbc:DocumentCurrencyCode>\n" +
            "  <cbc:BuyerReference>991-12345-67</cbc:BuyerReference>\n" +
            "  <cac:OrderReference>\n" +
            "    <cbc:ID>BEST-2026-0042</cbc:ID>\n" +
            "  </cac:OrderReference>\n" +
            "  <cac:AccountingSupplierParty>\n" +
            "    <cac:Party>\n" +
            "      <cbc:EndpointID schemeID=\"EM\">buchhaltung@musterbau.example</cbc:EndpointID>\n" +
            "      <cac:PartyName>\n" +
            "        <cbc:Name>Musterbau GmbH</cbc:Name>\n" +
            "      </cac:PartyName>\n" +
            "      <cac:PostalAddress>\n" +
            "        <cbc:StreetName>Musterstraße 12</cbc:StreetName>\n" +
            "        <cbc:CityName>Berlin</cbc:CityName>\n" +
            "        <cbc:PostalZone>10115</cbc:PostalZone>\n" +
            "        <cac:Country>\n" +
            "          <cbc:IdentificationCode>DE</cbc:IdentificationCode>\n" +
            "        </cac:Country>\n" +
            "      </cac:PostalAddress>\n" +
            "      <cac:PartyTaxScheme>\n" +
            "        <cbc:CompanyID>DE999999999</cbc:CompanyID>\n" +
            "        <cac:TaxScheme>\n" +
            "          <cbc:ID>VAT</cbc:ID>\n" +
            "        </cac:TaxScheme>\n" +
            "      </cac:PartyTaxScheme>\n" +
            "      <cac:PartyLegalEntity>\n" +
            "        <cbc:RegistrationName>Musterbau GmbH</cbc:RegistrationName>\n" +
            "      </cac:PartyLegalEntity>\n" +
            "      <cac:Contact>\n" +
            "        <cbc:Name>Sabine Beispiel</cbc:Name>\n" +
            "        <cbc:Telephone>+49 30 000000</cbc:Telephone>\n" +
            "        <cbc:ElectronicMail>service@musterbau.example</cbc:ElectronicMail>\n" +
            "      </cac:Contact>\n" +
            "    </cac:Party>\n" +
            "  </cac:AccountingSupplierParty>\n" +
            "  <cac:AccountingCustomerParty>\n" +
            "    <cac:Party>\n" +
            "      <cbc:EndpointID schemeID=\"EM\">einkauf@beispielkunde.example</cbc:EndpointID>\n" +
            "      <cac:PartyName>\n" +
            "        <cbc:Name>Beispielkunde AG</cbc:Name>\n" +
            "      </cac:PartyName>\n" +
            "      <cac:PostalAddress>\n" +
            "        <cbc:StreetName>Testweg 5</cbc:StreetName>\n" +
            "        <cbc:CityName>Hamburg</cbc:CityName>\n" +
            "        <cbc:PostalZone>20095</cbc:PostalZone>\n" +
            "        <cac:Country>\n" +
            "          <cbc:IdentificationCode>DE</cbc:IdentificationCode>\n" +
            "        </cac:Country>\n" +
            "      </cac:PostalAddress>\n" +
            "      <cac:PartyLegalEntity>\n" +
            "        <cbc:RegistrationName>Beispielkunde AG</cbc:RegistrationName>\n" +
            "      </cac:PartyLegalEntity>\n" +
            "    </cac:Party>\n" +
            "  </cac:AccountingCustomerParty>\n" +
            "  <cac:Delivery>\n" +
            "    <cbc:ActualDeliveryDate>2026-04-10</cbc:ActualDeliveryDate>\n" +
            "  </cac:Delivery>\n" +
            "  <cac:PaymentMeans>\n" +
            "    <cbc:PaymentMeansCode>58</cbc:PaymentMeansCode>\n" +
            "    <cbc:PaymentID>RE-2026-MUSTER-01</cbc:PaymentID>\n" +
            "    <cac:PayeeFinancialAccount>\n" +
            "      <cbc:ID>DE00000000000000000000</cbc:ID>\n" +
            "      <cbc:Name>Musterbau GmbH</cbc:Name>\n" +
            "      <cac:FinancialInstitutionBranch>\n" +
            "        <cbc:ID>TESTDEFFXXX</cbc:ID>\n" +
            "      </cac:FinancialInstitutionBranch>\n" +
            "    </cac:PayeeFinancialAccount>\n" +
            "  </cac:PaymentMeans>\n" +
            "  <cac:PaymentTerms>\n" +
            "    <cbc:Note>Zahlbar bis 15.05.2026 ohne Abzug oder mit 2 % Skonto innerhalb von 10 Tagen. #SKONTO#TAGE=10#PROZENT=2.00#</cbc:Note>\n" +
            "  </cac:PaymentTerms>\n" +
            "  <cac:TaxTotal>\n" +
            "    <cbc:TaxAmount currencyID=\"EUR\">190.00</cbc:TaxAmount>\n" +
            "    <cac:TaxSubtotal>\n" +
            "      <cbc:TaxableAmount currencyID=\"EUR\">1000.00</cbc:TaxableAmount>\n" +
            "      <cbc:TaxAmount currencyID=\"EUR\">190.00</cbc:TaxAmount>\n" +
            "      <cac:TaxCategory>\n" +
            "        <cbc:ID>S</cbc:ID>\n" +
            "        <cbc:Percent>19</cbc:Percent>\n" +
            "        <cac:TaxScheme>\n" +
            "          <cbc:ID>VAT</cbc:ID>\n" +
            "        </cac:TaxScheme>\n" +
            "      </cac:TaxCategory>\n" +
            "    </cac:TaxSubtotal>\n" +
            "  </cac:TaxTotal>\n" +
            "  <cac:LegalMonetaryTotal>\n" +
            "    <cbc:LineExtensionAmount currencyID=\"EUR\">1000.00</cbc:LineExtensionAmount>\n" +
            "    <cbc:TaxExclusiveAmount currencyID=\"EUR\">1000.00</cbc:TaxExclusiveAmount>\n" +
            "    <cbc:TaxInclusiveAmount currencyID=\"EUR\">1190.00</cbc:TaxInclusiveAmount>\n" +
            "    <cbc:PayableAmount currencyID=\"EUR\">1190.00</cbc:PayableAmount>\n" +
            "  </cac:LegalMonetaryTotal>\n" +
            "  <cac:InvoiceLine>\n" +
            "    <cbc:ID>1</cbc:ID>\n" +
            "    <cbc:InvoicedQuantity unitCode=\"HUR\">12.5</cbc:InvoicedQuantity>\n" +
            "    <cbc:LineExtensionAmount currencyID=\"EUR\">850.00</cbc:LineExtensionAmount>\n" +
            "    <cac:Item>\n" +
            "      <cbc:Description>Lieferung und Montage gemäß fiktiver Leistungsposition 1.2</cbc:Description>\n" +
            "      <cbc:Name>Trockenbau-Arbeiten Obergeschoss</cbc:Name>\n" +
            "      <cac:SellersItemIdentification>\n" +
            "        <cbc:ID>TB-102</cbc:ID>\n" +
            "      </cac:SellersItemIdentification>\n" +
            "      <cac:ClassifiedTaxCategory>\n" +
            "        <cbc:ID>S</cbc:ID>\n" +
            "        <cbc:Percent>19</cbc:Percent>\n" +
            "        <cac:TaxScheme>\n" +
            "          <cbc:ID>VAT</cbc:ID>\n" +
            "        </cac:TaxScheme>\n" +
            "      </cac:ClassifiedTaxCategory>\n" +
            "    </cac:Item>\n" +
            "    <cac:Price>\n" +
            "      <cbc:PriceAmount currencyID=\"EUR\">68.00</cbc:PriceAmount>\n" +
            "    </cac:Price>\n" +
            "  </cac:InvoiceLine>\n" +
            "  <cac:InvoiceLine>\n" +
            "    <cbc:ID>2</cbc:ID>\n" +
            "    <cbc:InvoicedQuantity unitCode=\"C62\">1</cbc:InvoicedQuantity>\n" +
            "    <cbc:LineExtensionAmount currencyID=\"EUR\">150.00</cbc:LineExtensionAmount>\n" +
            "    <cac:Item>\n" +
            "      <cbc:Description>Pauschale Anfahrt und Baustelleneinrichtung</cbc:Description>\n" +
            "      <cbc:Name>Baustelleneinrichtung</cbc:Name>\n" +
            "      <cac:SellersItemIdentification>\n" +
            "        <cbc:ID>BE-001</cbc:ID>\n" +
            "      </cac:SellersItemIdentification>\n" +
            "      <cac:ClassifiedTaxCategory>\n" +
            "        <cbc:ID>S</cbc:ID>\n" +
            "        <cbc:Percent>19</cbc:Percent>\n" +
            "        <cac:TaxScheme>\n" +
            "          <cbc:ID>VAT</cbc:ID>\n" +
            "        </cac:TaxScheme>\n" +
            "      </cac:ClassifiedTaxCategory>\n" +
            "    </cac:Item>\n" +
            "    <cac:Price>\n" +
            "      <cbc:PriceAmount currencyID=\"EUR\">150.00</cbc:PriceAmount>\n" +
            "    </cac:Price>\n" +
            "  </cac:InvoiceLine>\n" +
            "</ubl:Invoice>\n";

        internal const string SampleCiiXml =
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n" +
            "<rsm:CrossIndustryInvoice xmlns:rsm=\"urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100\"\n" +
            "                          xmlns:qdt=\"urn:un:unece:uncefact:data:standard:QualifiedDataType:100\"\n" +
            "                          xmlns:ram=\"urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100\"\n" +
            "                          xmlns:udt=\"urn:un:unece:uncefact:data:standard:UnqualifiedDataType:100\">\n" +
            "  <rsm:ExchangedDocumentContext>\n" +
            "    <ram:GuidelineSpecifiedDocumentContextParameter>\n" +
            "      <ram:ID>urn:cen.eu:en16931:2017</ram:ID>\n" +
            "    </ram:GuidelineSpecifiedDocumentContextParameter>\n" +
            "  </rsm:ExchangedDocumentContext>\n" +
            "  <rsm:ExchangedDocument>\n" +
            "    <ram:ID>RE-2026-MUSTER-02</ram:ID>\n" +
            "    <ram:TypeCode>380</ram:TypeCode>\n" +
            "    <ram:IssueDateTime>\n" +
            "      <udt:DateTimeString format=\"102\">20260420</udt:DateTimeString>\n" +
            "    </ram:IssueDateTime>\n" +
            "    <ram:IncludedNote>\n" +
            "      <ram:Content>Synthetische Beispielrechnung (ZUGFeRD/CII EN 16931) ohne echte Geschäftsdaten.</ram:Content>\n" +
            "    </ram:IncludedNote>\n" +
            "  </rsm:ExchangedDocument>\n" +
            "  <rsm:SupplyChainTradeTransaction>\n" +
            "    <ram:IncludedSupplyChainTradeLineItem>\n" +
            "      <ram:AssociatedDocumentLineDocument>\n" +
            "        <ram:LineID>1</ram:LineID>\n" +
            "      </ram:AssociatedDocumentLineDocument>\n" +
            "      <ram:SpecifiedTradeProduct>\n" +
            "        <ram:SellerAssignedID>SVC-100</ram:SellerAssignedID>\n" +
            "        <ram:Name>Monatliche IT-Wartung (Mustervertrag)</ram:Name>\n" +
            "        <ram:Description>Synthetische Wartungspauschale für April 2026</ram:Description>\n" +
            "      </ram:SpecifiedTradeProduct>\n" +
            "      <ram:SpecifiedLineTradeAgreement>\n" +
            "        <ram:NetPriceProductTradePrice>\n" +
            "          <ram:ChargeAmount>420.00</ram:ChargeAmount>\n" +
            "        </ram:NetPriceProductTradePrice>\n" +
            "      </ram:SpecifiedLineTradeAgreement>\n" +
            "      <ram:SpecifiedLineTradeDelivery>\n" +
            "        <ram:BilledQuantity unitCode=\"MON\">1</ram:BilledQuantity>\n" +
            "      </ram:SpecifiedLineTradeDelivery>\n" +
            "      <ram:SpecifiedLineTradeSettlement>\n" +
            "        <ram:ApplicableTradeTax>\n" +
            "          <ram:TypeCode>VAT</ram:TypeCode>\n" +
            "          <ram:CategoryCode>S</ram:CategoryCode>\n" +
            "          <ram:RateApplicablePercent>19.00</ram:RateApplicablePercent>\n" +
            "        </ram:ApplicableTradeTax>\n" +
            "        <ram:SpecifiedTradeSettlementLineMonetarySummation>\n" +
            "          <ram:LineTotalAmount>420.00</ram:LineTotalAmount>\n" +
            "        </ram:SpecifiedTradeSettlementLineMonetarySummation>\n" +
            "      </ram:SpecifiedLineTradeSettlement>\n" +
            "    </ram:IncludedSupplyChainTradeLineItem>\n" +
            "    <ram:IncludedSupplyChainTradeLineItem>\n" +
            "      <ram:AssociatedDocumentLineDocument>\n" +
            "        <ram:LineID>2</ram:LineID>\n" +
            "      </ram:AssociatedDocumentLineDocument>\n" +
            "      <ram:SpecifiedTradeProduct>\n" +
            "        <ram:SellerAssignedID>SUP-020</ram:SellerAssignedID>\n" +
            "        <ram:Name>Anwendersupport remote</ram:Name>\n" +
            "        <ram:Description>Fernunterstützung nach Aufwand</ram:Description>\n" +
            "      </ram:SpecifiedTradeProduct>\n" +
            "      <ram:SpecifiedLineTradeAgreement>\n" +
            "        <ram:NetPriceProductTradePrice>\n" +
            "          <ram:ChargeAmount>80.00</ram:ChargeAmount>\n" +
            "        </ram:NetPriceProductTradePrice>\n" +
            "      </ram:SpecifiedLineTradeAgreement>\n" +
            "      <ram:SpecifiedLineTradeDelivery>\n" +
            "        <ram:BilledQuantity unitCode=\"HUR\">3</ram:BilledQuantity>\n" +
            "      </ram:SpecifiedLineTradeDelivery>\n" +
            "      <ram:SpecifiedLineTradeSettlement>\n" +
            "        <ram:ApplicableTradeTax>\n" +
            "          <ram:TypeCode>VAT</ram:TypeCode>\n" +
            "          <ram:CategoryCode>S</ram:CategoryCode>\n" +
            "          <ram:RateApplicablePercent>19.00</ram:RateApplicablePercent>\n" +
            "        </ram:ApplicableTradeTax>\n" +
            "        <ram:SpecifiedTradeSettlementLineMonetarySummation>\n" +
            "          <ram:LineTotalAmount>240.00</ram:LineTotalAmount>\n" +
            "        </ram:SpecifiedTradeSettlementLineMonetarySummation>\n" +
            "      </ram:SpecifiedLineTradeSettlement>\n" +
            "    </ram:IncludedSupplyChainTradeLineItem>\n" +
            "    <ram:ApplicableHeaderTradeAgreement>\n" +
            "      <ram:BuyerReference>KST-2026-MUSTER</ram:BuyerReference>\n" +
            "      <ram:SellerTradeParty>\n" +
            "        <ram:Name>Musterdienst GmbH</ram:Name>\n" +
            "        <ram:DefinedTradeContact>\n" +
            "          <ram:PersonName>Max Muster</ram:PersonName>\n" +
            "          <ram:TelephoneUniversalCommunication>\n" +
            "            <ram:CompleteNumber>+49 89 000000</ram:CompleteNumber>\n" +
            "          </ram:TelephoneUniversalCommunication>\n" +
            "          <ram:EmailURIUniversalCommunication>\n" +
            "            <ram:URIID>kontakt@musterdienst.example</ram:URIID>\n" +
            "          </ram:EmailURIUniversalCommunication>\n" +
            "        </ram:DefinedTradeContact>\n" +
            "        <ram:PostalTradeAddress>\n" +
            "          <ram:PostcodeCode>80331</ram:PostcodeCode>\n" +
            "          <ram:LineOne>Dienstweg 8</ram:LineOne>\n" +
            "          <ram:CityName>München</ram:CityName>\n" +
            "          <ram:CountryID>DE</ram:CountryID>\n" +
            "        </ram:PostalTradeAddress>\n" +
            "        <ram:URIUniversalCommunication>\n" +
            "          <ram:URIID schemeID=\"EM\">rechnung@musterdienst.example</ram:URIID>\n" +
            "        </ram:URIUniversalCommunication>\n" +
            "        <ram:SpecifiedTaxRegistration>\n" +
            "          <ram:ID schemeID=\"VA\">DE888888888</ram:ID>\n" +
            "        </ram:SpecifiedTaxRegistration>\n" +
            "      </ram:SellerTradeParty>\n" +
            "      <ram:BuyerTradeParty>\n" +
            "        <ram:Name>Beispielkunde AG</ram:Name>\n" +
            "        <ram:PostalTradeAddress>\n" +
            "          <ram:PostcodeCode>20095</ram:PostcodeCode>\n" +
            "          <ram:LineOne>Testweg 5</ram:LineOne>\n" +
            "          <ram:CityName>Hamburg</ram:CityName>\n" +
            "          <ram:CountryID>DE</ram:CountryID>\n" +
            "        </ram:PostalTradeAddress>\n" +
            "        <ram:URIUniversalCommunication>\n" +
            "          <ram:URIID schemeID=\"EM\">einkauf@beispielkunde.example</ram:URIID>\n" +
            "        </ram:URIUniversalCommunication>\n" +
            "      </ram:BuyerTradeParty>\n" +
            "      <ram:BuyerOrderReferencedDocument>\n" +
            "        <ram:IssuerAssignedID>PO-2026-0099</ram:IssuerAssignedID>\n" +
            "      </ram:BuyerOrderReferencedDocument>\n" +
            "    </ram:ApplicableHeaderTradeAgreement>\n" +
            "    <ram:ApplicableHeaderTradeDelivery>\n" +
            "      <ram:ActualDeliverySupplyChainEvent>\n" +
            "        <ram:OccurrenceDateTime>\n" +
            "          <udt:DateTimeString format=\"102\">20260418</udt:DateTimeString>\n" +
            "        </ram:OccurrenceDateTime>\n" +
            "      </ram:ActualDeliverySupplyChainEvent>\n" +
            "    </ram:ApplicableHeaderTradeDelivery>\n" +
            "    <ram:ApplicableHeaderTradeSettlement>\n" +
            "      <ram:PaymentReference>RE-2026-MUSTER-02</ram:PaymentReference>\n" +
            "      <ram:InvoiceCurrencyCode>EUR</ram:InvoiceCurrencyCode>\n" +
            "      <ram:SpecifiedTradeSettlementPaymentMeans>\n" +
            "        <ram:TypeCode>58</ram:TypeCode>\n" +
            "        <ram:PayeePartyCreditorFinancialAccount>\n" +
            "          <ram:IBANID>DE00000000000000000000</ram:IBANID>\n" +
            "          <ram:AccountName>Musterdienst GmbH</ram:AccountName>\n" +
            "        </ram:PayeePartyCreditorFinancialAccount>\n" +
            "        <ram:PayeeSpecifiedCreditorFinancialInstitution>\n" +
            "          <ram:BICID>TESTDEFFXXX</ram:BICID>\n" +
            "        </ram:PayeeSpecifiedCreditorFinancialInstitution>\n" +
            "      </ram:SpecifiedTradeSettlementPaymentMeans>\n" +
            "      <ram:ApplicableTradeTax>\n" +
            "        <ram:CalculatedAmount>125.40</ram:CalculatedAmount>\n" +
            "        <ram:TypeCode>VAT</ram:TypeCode>\n" +
            "        <ram:BasisAmount>660.00</ram:BasisAmount>\n" +
            "        <ram:CategoryCode>S</ram:CategoryCode>\n" +
            "        <ram:RateApplicablePercent>19.00</ram:RateApplicablePercent>\n" +
            "      </ram:ApplicableTradeTax>\n" +
            "      <ram:SpecifiedTradePaymentTerms>\n" +
            "        <ram:Description>Zahlbar innerhalb von 14 Tagen ohne Abzug.</ram:Description>\n" +
            "        <ram:DueDateDateTime>\n" +
            "          <udt:DateTimeString format=\"102\">20260504</udt:DateTimeString>\n" +
            "        </ram:DueDateDateTime>\n" +
            "      </ram:SpecifiedTradePaymentTerms>\n" +
            "      <ram:SpecifiedTradeSettlementHeaderMonetarySummation>\n" +
            "        <ram:LineTotalAmount>660.00</ram:LineTotalAmount>\n" +
            "        <ram:TaxBasisTotalAmount>660.00</ram:TaxBasisTotalAmount>\n" +
            "        <ram:TaxTotalAmount currencyID=\"EUR\">125.40</ram:TaxTotalAmount>\n" +
            "        <ram:GrandTotalAmount>785.40</ram:GrandTotalAmount>\n" +
            "        <ram:DuePayableAmount>785.40</ram:DuePayableAmount>\n" +
            "      </ram:SpecifiedTradeSettlementHeaderMonetarySummation>\n" +
            "    </ram:ApplicableHeaderTradeSettlement>\n" +
            "  </rsm:SupplyChainTradeTransaction>\n" +
            "</rsm:CrossIndustryInvoice>\n";

        internal static string[] SaveSamplesToFolder(string folder) {
            string targetFolder = JobProtocol.LocalDirectory(folder);
            string ublPath = WriteFileWithoutOverwrite(targetFolder, UblFileName, SampleUblXml);
            string ciiPath = WriteFileWithoutOverwrite(targetFolder, CiiFileName, SampleCiiXml);
            return new string[] { ublPath, ciiPath };
        }

        private static string WriteFileWithoutOverwrite(string folder, string fileName, string content) {
            byte[] bytes = new UTF8Encoding(false).GetBytes(content);
            string stem = Path.GetFileNameWithoutExtension(fileName);
            string extension = Path.GetExtension(fileName);
            for (int i = 1; i <= 1000; i++) {
                string candidate = i == 1
                    ? fileName
                    : stem + " (" + i.ToString(CultureInfo.InvariantCulture) + ")" + extension;
                string path = Path.Combine(folder, candidate);
                try {
                    using (var stream = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
                        stream.Write(bytes, 0, bytes.Length);
                        stream.Flush(true);
                    }
                    return path;
                } catch (IOException) {
                    if (File.Exists(path) || Directory.Exists(path)) continue;
                    throw;
                }
            }
            string fallbackPath = Path.Combine(folder, stem + "-" + Guid.NewGuid().ToString("N") + extension);
            using (var fallbackStream = new FileStream(fallbackPath, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
                fallbackStream.Write(bytes, 0, bytes.Length);
                fallbackStream.Flush(true);
            }
            return fallbackPath;
        }
    }
}
