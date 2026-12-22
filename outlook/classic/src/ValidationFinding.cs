using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace EInvoiceViewer.OutlookClassic {
    internal sealed class ValidationFinding {
        internal readonly string Rule, Level, Message, Location, Scope;
        internal ValidationFinding(string rule,string level,string message,string location=null,string scope=null) {
            Rule=Bound(rule,120);Level=Bound(level,40);Message=Bound(message,1500);
            Location=Bound(location,512);Scope=Bound(scope,80);
        }
        private static string Bound(string value,int limit) {
            return value==null ? "" : value.Length>limit ? value.Substring(0,limit)+"…" : value;
        }
        internal string GermanLevel {
            get {
                switch(Level.ToLowerInvariant()) {
                    case "error": case "fatal": return "Fehler";
                    case "warning": case "warn": return "Warnung";
                    case "info": case "information": case "hint": return "Hinweis";
                    default: return "Nicht ausgewiesen";
                }
            }
        }
        // Display-only explanations. Never make a ruling or run a second validator.
        internal string Explanation {
            get {
                if(String.IsNullOrEmpty(Rule)) return "";
                switch(Rule) {
                    case "BR-01": return "Die Geschäftsprozess-Kennung (BT-24 / Spezifikationskennung) fehlt.";
                    case "BR-02": return "Die Rechnungsnummer (BT-1) fehlt.";
                    case "BR-03": return "Das Rechnungsdatum (BT-2) fehlt.";
                    case "BR-04": return "Die Rechnung muss eine Dokumenttyp-Kennung (BT-3) besitzen.";
                    case "BR-05": return "Die Rechnungswährung (BT-5) fehlt.";
                    case "BR-06": return "Der Name des Verkäufers (BT-27) fehlt.";
                    case "BR-07": return "Der Name des Käufers (BT-44) fehlt.";
                    case "BR-08": return "Die Postanschrift des Verkäufers (BG-5) fehlt.";
                    case "BR-09": return "Der Ländercode in der Verkäuferanschrift (BT-40) fehlt.";
                    case "BR-10": return "Die Postanschrift des Käufers (BG-8) fehlt.";
                    case "BR-11": return "Der Ländercode in der Käuferanschrift (BT-55) fehlt.";
                    case "BR-12": return "Der Nettobetrag aller Positionen (BT-106) fehlt.";
                    case "BR-13": return "Der Netto-Gesamtbetrag (BT-109) fehlt.";
                    case "BR-14": return "Der Brutto-Gesamtbetrag (BT-112) fehlt.";
                    case "BR-15": return "Der offene Zahlbetrag (BT-115) fehlt.";
                    case "BR-16": return "Die Rechnung muss mindestens eine Position (BG-25) enthalten.";
                    case "BR-17": return "Der Name des Zahlungsempfängers (BT-59) fehlt, obwohl ein Zahlungsempfänger angegeben ist.";
                    case "BR-18": return "Der Name des Steuervertreters des Verkäufers (BT-62) fehlt.";
                    case "BR-19": return "Die Postanschrift des Steuervertreters (BG-12) fehlt.";
                    case "BR-20": return "Der Ländercode in der Anschrift des Steuervertreters (BT-69) fehlt.";
                    case "BR-21": return "Die Positionskennung (BT-126) fehlt.";
                    case "BR-22": return "Die abgerechnete Menge einer Position (BT-129) fehlt.";
                    case "BR-23": return "Der Mengeneinheitencode einer Position (BT-130) fehlt.";
                    case "BR-24": return "Der Nettobetrag einer Position (BT-131) fehlt.";
                    case "BR-25": return "Der Artikel-/Leistungsname einer Position (BT-153) fehlt.";
                    case "BR-26": return "Der Netto-Einzelpreis einer Position (BT-146) fehlt.";
                    case "BR-27": return "Der Netto-Einzelpreis einer Position (BT-146) darf nicht negativ sein.";
                    case "BR-28": return "Der Brutto-Einzelpreis einer Position (BT-148) darf nicht negativ sein.";
                    case "BR-29": return "Wenn Start- und Enddatum des Leistungszeitraums (BG-14) angegeben sind, darf das Enddatum nicht vor dem Startdatum liegen.";
                    case "BR-30": return "Wenn Start- und Enddatum des Positions-Abrechnungszeitraums (BG-26) angegeben sind, darf das Enddatum nicht vor dem Startdatum liegen.";
                    case "BR-31": return "Der Betrag eines Abschlags auf Dokumentebene (BT-92) fehlt.";
                    case "BR-32": return "Jeder Abschlag auf Dokumentebene (BG-20) muss einen Umsatzsteuer-Kategoriecode (BT-95) haben.";
                    case "BR-33": return "Jeder Abschlag auf Dokumentebene (BG-20) muss einen Grund (BT-97) oder einen Code (BT-98) angeben.";
                    case "BR-36": return "Der Betrag eines Zuschlags auf Dokumentebene (BT-99) fehlt.";
                    case "BR-37": return "Jeder Zuschlag auf Dokumentebene (BG-21) muss einen Umsatzsteuer-Kategoriecode (BT-102) haben.";
                    case "BR-38": return "Jeder Zuschlag auf Dokumentebene (BG-21) muss einen Grund (BT-104) oder einen Code (BT-105) angeben.";
                    case "BR-41": return "Der Betrag eines Positionsabschlags (BT-136) fehlt.";
                    case "BR-42": return "Jeder Positionsabschlag (BG-27) muss einen Grund (BT-139) oder einen Code (BT-140) angeben.";
                    case "BR-43": return "Der Betrag eines Positionszuschlags (BT-141) fehlt.";
                    case "BR-44": return "Jeder Positionszuschlag (BG-28) muss einen Grund (BT-144) oder einen Code (BT-145) angeben.";
                    case "BR-45": return "Jede Steueraufschlüsselung (BG-23) muss eine Bemessungsgrundlage (BT-116) enthalten.";
                    case "BR-46": return "Jede Steueraufschlüsselung (BG-23) muss einen Steuerbetrag (BT-117) enthalten.";
                    case "BR-47": return "Jede Steueraufschlüsselung (BG-23) muss einen Umsatzsteuer-Kategoriecode (BT-118) enthalten.";
                    case "BR-48": return "Jede Steueraufschlüsselung (BG-23) muss einen Umsatzsteuersatz (BT-119) angeben, sofern nicht O (nicht steuerbar).";
                    case "BR-49": return "Die Zahlungsanweisung (BG-16) muss einen Zahlungsart-Code (BT-81) enthalten.";
                    case "BR-50": return "Die Kennung des Zahlungskontos (BT-84, z. B. IBAN) fehlt bei Überweisung.";
                    case "BR-51": return "Die letzten 4–6 Ziffern der Zahlungskarte (BT-87) fehlen bei Kartenzahlung (BG-18).";
                    case "BR-52": return "Jedes Dokumenten-Anhängsel (BG-24) muss eine Referenzkennung (BT-122) besitzen.";
                    case "BR-53": return "Wenn eine Steuerwährung (BT-6) angegeben ist, muss der Gesamtsteuerbetrag in Steuerwährung (BT-111) vorhanden sein.";
                    case "BR-54": return "Jedes Artikelmerkmal (BG-32) muss sowohl Bezeichnung (BT-160) als auch Wert (BT-161) haben.";
                    case "BR-55": return "Jede Referenz auf eine vorangegangene Rechnung (BG-3) muss die Rechnungsnummer (BT-25) enthalten.";
                    case "BR-56": return "Der Steuervertreter des Verkäufers (BG-11) muss eine USt-IdNr. (BT-63) besitzen.";
                    case "BR-57": return "Jede Lieferanschrift (BG-13) muss einen Ländercode (BT-80) enthalten.";
                    case "BR-61": return "Bei Zahlungsart Überweisung (30 oder 58) muss die Zahlungskonto-Kennung (BT-84, z. B. IBAN) angegeben sein.";
                    case "BR-62": return "Der Verkäufer muss eine elektronische Adresse (BT-34) besitzen (sofern vom Profil gefordert).";
                    case "BR-63": return "Der Käufer muss eine elektronische Adresse (BT-49) besitzen (sofern vom Profil gefordert).";
                    case "BR-64": return "Der Artikelpreis-Abschlag (BT-147) muss die Differenz zwischen Brutto- und Netto-Einzelpreis abbilden.";
                    case "BR-65": return "Der Gesamtsteuerbetrag in Steuerwährung (BT-111) darf nur einmal vorkommen und muss die Steuerwährung (BT-6) verwenden.";
                    case "BR-CL-01": return "Der Dokumenttyp-Code (BT-3) ist nicht in der zulässigen UNTDID-1001-Codeliste enthalten.";
                    case "BR-CL-03": return "Der Rechnungswährungscode (BT-5) steht nicht in der ISO-4217-Codeliste.";
                    case "BR-CL-04": return "Der Währungscode der Rechnung steht nicht in der vorgesehenen Codeliste. Bitte den dreistelligen Währungscode prüfen.";
                    case "BR-CL-05": return "Der Steuerwährungscode (BT-6) steht nicht in der ISO-4217-Codeliste.";
                    case "BR-CL-10": return "Ein Kennungstyp-Code (schemeID) entspricht nicht der ISO-6523-Codeliste.";
                    case "BR-CL-11": return "Der Kennungstyp-Code einer Artikel-/Standard-ID entspricht nicht der ISO-6523-Codeliste.";
                    case "BR-CL-14": return "Der Ländercode steht nicht in der ISO-3166-1-Codeliste.";
                    case "BR-CL-15": return "Der Ländercode in einer weiteren Anschrift (Steuervertreter/Lieferort) steht nicht in der ISO-3166-1-Codeliste.";
                    case "BR-CL-16": return "Der Zahlungsart-Code (BT-81) steht nicht in der UNTDID-4461-Codeliste.";
                    case "BR-CL-17": return "Der Umsatzsteuer-Kategoriecode (BT-118/BT-151) ist nicht in der UNCL5305-Codeliste zulässig.";
                    case "BR-CL-18": return "Der Umsatzsteuer-Befreiungsgrundcode steht nicht in der VATEX-Codeliste.";
                    case "BR-CL-19": return "Der Grundcode für Abschläge (BT-98/BT-140) steht nicht in der UNCL5189-Codeliste.";
                    case "BR-CL-20": return "Der Grundcode für Zuschläge (BT-105/BT-145) steht nicht in der UNCL7161-Codeliste.";
                    case "BR-CL-21": return "Der Objektreferenz-Typcode (BT-18/BT-128) entspricht nicht der UNCL1153-Codeliste.";
                    case "BR-CL-23": return "Die Mengeneinheit steht nicht in der zulässigen UN/ECE-Codeliste.";
                    case "BR-CL-25": return "Der Kennungstyp der elektronischen Adresse (BT-34/BT-49) steht nicht in der EAS-Codeliste.";
                    case "BR-CO-03": return "Der Umsatzsteuersatz muss für alle Steueraufschlüsselungen derselben Kategorie konsistent mit den Positionen sein.";
                    case "BR-CO-04": return "Jede Rechnungsposition (BG-25) muss mit einem Umsatzsteuer-Kategoriecode (BT-151) versehen sein.";
                    case "BR-CO-05": return "Der Grundcode für einen Abschlag auf Dokumentebene stimmt nicht mit der Zuordnung überein.";
                    case "BR-CO-06": return "Der Grundcode für einen Zuschlag auf Dokumentebene stimmt nicht mit der Zuordnung überein.";
                    case "BR-CO-09": return "Die USt-IdNr. von Verkäufer, Steuervertreter und Käufer muss mit einem gültigen ISO-3166-1-Länderpräfix beginnen.";
                    case "BR-CO-10": return "Der Nettobetrag der Positionen (BT-106) entspricht nicht der Summe aller Positions-Nettobeträge.";
                    case "BR-CO-11": return "Die Summe der Abschläge auf Dokumentebene (BT-107) stimmt nicht mit den Einzelabschlägen überein.";
                    case "BR-CO-12": return "Die Summe der Zuschläge auf Dokumentebene (BT-108) stimmt nicht mit den Einzelzuschlägen überein.";
                    case "BR-CO-13": return "Der Netto-Gesamtbetrag (BT-109) passt nicht zu Positionssumme, Abschlägen und Zuschlägen.";
                    case "BR-CO-14": return "Der Gesamtsteuerbetrag (BT-110) entspricht nicht der Summe der Steueraufschlüsselungen.";
                    case "BR-CO-15": return "Der Brutto-Gesamtbetrag (BT-112) passt nicht zu Netto-Gesamtbetrag plus Gesamtsteuerbetrag.";
                    case "BR-CO-16": return "Der Zahlbetrag passt nicht zu Bruttosumme, Vorauszahlungen und Rundungsbetrag.";
                    case "BR-CO-17": return "Der Umsatzsteuerbetrag dieser Kategorie passt nicht zu Bemessungsgrundlage und Steuersatz.";
                    case "BR-CO-18": return "Die Rechnung muss mindestens eine Steueraufschlüsselung (BG-23) enthalten.";
                    case "BR-CO-19": return "Wenn ein Leistungszeitraum (BG-14) angegeben ist, müssen Start- und Enddatum konsistent sein.";
                    case "BR-CO-20": return "Wenn ein Positions-Abrechnungszeitraum (BG-26) angegeben ist, müssen Start- und Enddatum konsistent sein.";
                    case "BR-CO-21": return "Jeder Abschlag auf Dokumentebene (BG-20) muss einen Textgrund (BT-97) oder Code (BT-98) tragen.";
                    case "BR-CO-22": return "Jeder Zuschlag auf Dokumentebene (BG-21) muss einen Textgrund (BT-104) oder Code (BT-105) tragen.";
                    case "BR-CO-23": return "Jeder Positionsabschlag (BG-27) muss einen Textgrund (BT-139) oder Code (BT-140) tragen.";
                    case "BR-CO-24": return "Jeder Positionszuschlag (BG-28) muss einen Textgrund (BT-144) oder Code (BT-145) tragen.";
                    case "BR-CO-25": return "Bei positivem Zahlbetrag fehlt entweder das Fälligkeitsdatum (BT-9) oder eine Zahlungsbedingung (BT-20).";
                    case "BR-CO-26": return "Der Verkäufer muss mindestens eine Steuerkennung angeben: USt-IdNr. (BT-31), Steuernummer (BT-32) oder die des Steuervertreters (BT-63).";
                    case "BR-DEC-09": return "Der Positions-Nettobetrag (BT-131) hat mehr als zwei Nachkommastellen.";
                    case "BR-DEC-10": return "Der Betrag eines Positionsabschlags (BT-136) hat mehr als zwei Nachkommastellen.";
                    case "BR-DEC-11": return "Der Betrag eines Positionszuschlags (BT-141) hat mehr als zwei Nachkommastellen.";
                    case "BR-DEC-12": return "Der Nettobetrag aller Positionen (BT-106) hat mehr als zwei Nachkommastellen.";
                    case "BR-DEC-13": return "Die Summe der Abschläge auf Dokumentebene (BT-107) hat mehr als zwei Nachkommastellen.";
                    case "BR-DEC-14": return "Die Summe der Zuschläge auf Dokumentebene (BT-108) hat mehr als zwei Nachkommastellen.";
                    case "BR-DEC-15": return "Der Netto-Gesamtbetrag (BT-109) hat mehr als zwei Nachkommastellen.";
                    case "BR-DEC-16": return "Der Gesamtsteuerbetrag (BT-110) hat mehr als zwei Nachkommastellen.";
                    case "BR-DEC-17": return "Der Brutto-Gesamtbetrag (BT-112) hat mehr als zwei Nachkommastellen.";
                    case "BR-DEC-18": return "Der offene Zahlbetrag hat mehr als zwei Nachkommastellen.";
                    case "BR-DEC-19": return "Der Gesamtsteuerbetrag in Steuerwährung (BT-111) hat mehr als zwei Nachkommastellen.";
                    case "BR-DEC-20": return "Die Steuerbemessungsgrundlage (BT-116) hat mehr als zwei Nachkommastellen.";
                    case "BR-DEC-21": return "Der Steuerbetrag einer Kategorie (BT-117) hat mehr als zwei Nachkommastellen.";
                    case "BR-DEC-22": return "Die Vorauszahlungen (BT-113) haben mehr als zwei Nachkommastellen.";
                    case "BR-DEC-23": return "Der Rundungsbetrag (BT-114) hat mehr als zwei Nachkommastellen.";
                    case "BR-DE-1": return "Angaben zu Zahlungsbedingungen oder Zahlungsanweisungen fehlen (XRechnung).";
                    case "BR-DE-2": return "Kontaktangaben des Verkäufers (Name, Telefon, E-Mail) fehlen oder sind unvollständig (BG-6).";
                    case "BR-DE-3": return "Die Stadt in der Verkäuferanschrift (BT-37) fehlt.";
                    case "BR-DE-4": return "Die Postleitzahl in der Verkäuferanschrift (BT-38) fehlt.";
                    case "BR-DE-5": return "Der Kontaktname des Verkäufers (BT-41) fehlt (BG-6).";
                    case "BR-DE-6": return "Die Telefonnummer des Verkäuferkontakts (BT-42) fehlt (BG-6).";
                    case "BR-DE-7": return "Die E-Mail-Adresse des Verkäuferkontakts (BT-43) fehlt (BG-6).";
                    case "BR-DE-8": return "Die Stadt in der Käuferanschrift (BT-52) fehlt.";
                    case "BR-DE-9": return "Die Postleitzahl in der Käuferanschrift (BT-53) fehlt.";
                    case "BR-DE-10": return "Die Stadt in der Lieferanschrift (BT-77) fehlt.";
                    case "BR-DE-11": return "Die Postleitzahl in der Lieferanschrift (BT-78) fehlt.";
                    case "BR-DE-13": return "Die Zahlungsanweisung (BG-16) enthält nicht die für XRechnung erforderlichen Angaben (z. B. Zahlungsart).";
                    case "BR-DE-14": return "Der Steuersatz (BT-119) muss bei XRechnung angegeben sein, wenn die Steuerkategorie einen Satz erfordert.";
                    case "BR-DE-15": return "Die Käuferreferenz (BT-10) fehlt. Bitte die vom Empfänger angegebene Referenz eintragen.";
                    case "BR-DE-16": return "Bei steuerpflichtigen Umsätzen muss eine USt-IdNr. (BT-31), Steuernummer (BT-32) oder Steuervertreter-USt-IdNr. (BT-63) vorliegen.";
                    case "BR-DE-17": return "Der Dokumenttyp-Code ist für XRechnung nicht zulässig.";
                    case "BR-DE-18": return "Die Skonto-Angabe in den Zahlungsbedingungen (BT-20) entspricht nicht dem XRechnung-Format (#SKONTO#...).";
                    case "BR-DE-19": return "Die angegebene IBAN besteht die formale Prüfung nicht. Bitte IBAN prüfen; das sagt nichts über den Kontoinhaber aus.";
                    case "BR-DE-20": return "Die IBAN der Abbuchung (BT-91) bei SEPA-Lastschrift besteht die formale Prüfung nicht.";
                    case "BR-DE-21": return "Bei XRechnung muss eine zulässige Spezifikationskennung angegeben sein.";
                    case "BR-DE-22": return "Dateinamen eingebetteter Dokumente (BT-125) müssen innerhalb der Rechnung eindeutig sein.";
                    case "BR-DE-23": return "Angaben zur Zahlungsart (z. B. Überweisung, Lastschrift) fehlen oder passen nicht zu den Kontodaten.";
                    case "BR-DE-24": return "Bei Zahlungsart Überweisung (30/58) muss mindestens eine Kontoverbindung angegeben sein (BG-17).";
                    case "BR-DE-25": return "Bei Zahlungsart Lastschrift (49/59) muss die Mandatsreferenz (BT-89) oder Abbuchungs-IBAN (BT-91) angegeben sein.";
                    case "BR-DE-26": return "Bei Korrekturrechnungen (Code 384) sollte eine Referenz auf die vorherige Rechnung (BG-3) angegeben werden.";
                    case "BR-DE-27": return "Die Telefonnummer des Verkäuferkontakts (BT-42) enthält zu wenige Ziffern oder ein unzulässiges Format.";
                    case "BR-DE-28": return "Die E-Mail-Adresse des Verkäuferkontakts (BT-43) entspricht nicht dem gültigen E-Mail-Format.";
                    case "BR-S-01": return "Bei mindestens einer Position oder Zu-/Abschlag mit Normalsatz (S) fehlt die Steueraufschlüsselung mit Code S.";
                    case "BR-S-05": return "Jede Position mit Kategorie Normalsatz (S) muss einen Steuersatz größer als 0 % besitzen.";
                    case "BR-S-08": return "Die Steuerbemessungsgrundlage zum Normalsatz (S) stimmt nicht mit der Summe der betroffenen Positionen/Zu-/Abschläge überein.";
                    case "BR-S-09": return "Der Steuerbetrag zum Normalsatz (S) passt nicht zur Bemessungsgrundlage und dem Steuersatz.";
                    case "BR-S-10": return "Bei Normalsatz (S) darf kein Steuerbefreiungsgrund angegeben sein.";
                    case "BR-Z-01": return "Bei Positionen oder Zu-/Abschlägen mit Nullsatz (Z) muss genau eine Steueraufschlüsselung mit Code Z existieren.";
                    case "BR-Z-05": return "Der Steuersatz einer Position mit Kategorie Nullsatz (Z) muss 0 % betragen.";
                    case "BR-Z-08": return "Die Bemessungsgrundlage für den Nullsatz (Z) stimmt nicht mit den Positionen überein.";
                    case "BR-Z-09": return "Der Steuerbetrag für den Nullsatz (Z) muss 0,00 betragen.";
                    case "BR-Z-10": return "Bei Nullsatz (Z) darf kein Steuerbefreiungsgrund angegeben sein.";
                    case "BR-E-01": return "Bei steuerbefreiten Positionen (E) muss genau eine Steueraufschlüsselung mit Code E existieren.";
                    case "BR-E-05": return "Der Steuersatz einer steuerbefreiten Position (E) muss 0 % betragen.";
                    case "BR-E-08": return "Die Bemessungsgrundlage für steuerbefreite Umsätze (E) stimmt nicht mit den Positionen überein.";
                    case "BR-E-09": return "Der Steuerbetrag für steuerbefreite Umsätze (E) muss 0,00 betragen.";
                    case "BR-E-10": return "Bei Steuerbefreiung (E) muss ein Befreiungsgrund (BT-120) oder Code (BT-121) angegeben sein.";
                    case "BR-AE-01": return "Bei Reverse-Charge-Positionen (AE) muss genau eine Steueraufschlüsselung mit Code AE existieren.";
                    case "BR-AE-05": return "Der Steuersatz einer Reverse-Charge-Position (AE) muss 0 % betragen.";
                    case "BR-AE-08": return "Die Bemessungsgrundlage für Reverse-Charge-Umsätze (AE) stimmt nicht mit den Positionen überein.";
                    case "BR-AE-09": return "Der Steuerbetrag für Reverse-Charge-Umsätze (AE) muss 0,00 betragen.";
                    case "BR-AE-10": return "Bei Reverse Charge (AE) muss ein Steuerbefreiungsgrund oder Code (z. B. VATEX-EU-AE) angegeben sein.";
                    case "BR-IC-01": return "Bei innergemeinschaftlichen Lieferungen (K) muss genau eine Steueraufschlüsselung mit Code K existieren.";
                    case "BR-IC-05": return "Der Steuersatz einer innergemeinschaftlichen Lieferung (K) muss 0 % betragen.";
                    case "BR-IC-08": return "Die Bemessungsgrundlage für innergemeinschaftliche Lieferungen (K/IC) stimmt nicht mit den Positionen überein.";
                    case "BR-IC-09": return "Der Steuerbetrag für innergemeinschaftliche Lieferungen (K) muss 0,00 betragen.";
                    case "BR-IC-10": return "Bei innergemeinschaftlicher Lieferung (K) muss ein Befreiungsgrund oder Code (z. B. VATEX-EU-IC) angegeben sein.";
                    case "BR-IC-11": return "Bei innergemeinschaftlicher Lieferung (K) muss das Lieferdatum (BT-72) oder ein Leistungszeitraum (BG-14) angegeben sein.";
                    case "BR-IC-12": return "Bei innergemeinschaftlicher Lieferung (K) muss das Bestimmungsland (BT-80) angegeben sein.";
                    case "BR-G-01": return "Bei steuerfreier Ausfuhrlieferung (G) muss genau eine Steueraufschlüsselung mit Code G existieren.";
                    case "BR-G-08": return "Die Bemessungsgrundlage für Ausfuhrlieferungen (G) stimmt nicht mit den Positionen überein.";
                    case "BR-G-09": return "Der Steuerbetrag für Ausfuhrlieferungen (G) muss 0,00 betragen.";
                    case "BR-G-10": return "Bei Ausfuhrlieferung (G) muss ein Befreiungsgrund oder Code (z. B. VATEX-EU-G) angegeben sein.";
                    case "BR-O-01": return "Bei nicht steuerbaren Umsätzen (O) muss genau eine Steueraufschlüsselung mit Code O existieren.";
                    case "BR-O-08": return "Die Bemessungsgrundlage für nicht steuerbare Umsätze (O) stimmt nicht mit den Positionen überein.";
                    case "BR-O-09": return "Der Steuerbetrag für nicht steuerbare Umsätze (O) muss 0,00 betragen.";
                    case "BR-O-10": return "Bei nicht steuerbaren Umsätzen (O) muss ein Grund oder Code (z. B. VATEX-EU-O) angegeben sein.";
                    default:
                        if(Rule.StartsWith("cvc-complex-type.",StringComparison.Ordinal))
                            return "XML-Schemafehler (Struktur/Elementfolge): Der Aufbau eines XML-Elements entspricht nicht dem vorgeschriebenen XSD-Schema.";
                        if(Rule.StartsWith("cvc-datatype-valid.",StringComparison.Ordinal) ||
                           Rule.StartsWith("cvc-type.",StringComparison.Ordinal) ||
                           Rule.StartsWith("cvc-pattern-valid",StringComparison.Ordinal) ||
                           Rule.StartsWith("cvc-enumeration-valid",StringComparison.Ordinal) ||
                           Rule.StartsWith("cvc-minLength-valid",StringComparison.Ordinal) ||
                           Rule.StartsWith("cvc-maxLength-valid",StringComparison.Ordinal))
                            return "XML-Schemafehler (Wertformat): Ein Feldwert entspricht nicht dem erlaubten Datentyp, Muster oder Wertebereich.";
                        if(Rule.StartsWith("cvc-elt.",StringComparison.Ordinal))
                            return "XML-Schemafehler (Elementdeklaration): Ein Element ist unbekannt, falsch platziert oder sein Namespace passt nicht.";
                        if(Rule.StartsWith("cvc-attribute.",StringComparison.Ordinal))
                            return "XML-Schemafehler (Attribut): Ein Attribut ist ungültig oder fehlt.";
                        if(Rule.StartsWith("cvc-",StringComparison.Ordinal))
                            return "XML-Schemafehler: Die XML-Datei weicht vom zugrundeliegenden XSD-Schema ab.";
                        return "";
                }
            }
        }
    }

    internal enum ValidationAreaStatus { Passed, Failed, Warnings, NotChecked, NotApplicable }

    internal sealed class ValidationAreaSummary {
        internal readonly string Name;
        internal ValidationAreaStatus Status;
        internal int Errors,Warnings,Hints;
        internal ValidationAreaSummary(string name,ValidationAreaStatus status) {Name=name;Status=status;}
        internal string StatusText {
            get {
                switch(Status) {
                    case ValidationAreaStatus.Passed: return "Bestanden";
                    case ValidationAreaStatus.Failed: return "Fehlgeschlagen";
                    case ValidationAreaStatus.Warnings: return "Warnungen";
                    case ValidationAreaStatus.NotApplicable: return "Nicht zutreffend";
                    default: return "Nicht geprüft / technisch unvollständig";
                }
            }
        }
    }

    internal static class ValidationOverview {
        internal const string AreaXsd="XML / XSD-Schema";
        internal const string AreaEn16931="EN 16931 (Geschäftsregeln)";
        internal const string AreaXRechnung="XRechnung-Zusatzregeln";
        internal const string AreaHybridProfile="ZUGFeRD-/Factur-X-Profilregeln";
        internal const string AreaPdfA="PDF/A-Konformität";
        internal const string AreaHybridContainer="Hybridcontainer / Einbettung / Metadaten";

        internal static bool IsHybridXRechnung(CheckReport report) {
            return report!=null && report.Profile!=null &&
                report.Profile.StartsWith("ZUGFeRD / Factur-X · XRECHNUNG",StringComparison.Ordinal);
        }

        internal static string AreaForFinding(ValidationFinding finding,bool isHybrid,bool isRestrictedHybrid,bool isHybridXRechnung=false) {
            if(finding==null) return isHybrid && !isHybridXRechnung ? AreaHybridProfile : AreaXRechnung;
            string code=finding.Rule??"";
            if(code.StartsWith("cvc-",StringComparison.Ordinal) || code.StartsWith("XSD",StringComparison.OrdinalIgnoreCase))
                return AreaXsd;
            if(isHybrid) {
                if(String.Equals(finding.Scope,"PDF/A-/Hybridcontainer",StringComparison.Ordinal))
                    return code.IndexOf("XMP",StringComparison.OrdinalIgnoreCase)>=0 ? AreaHybridContainer : AreaPdfA;
                if(isHybridXRechnung) {
                    if(code.StartsWith("BR-DE",StringComparison.Ordinal)) return AreaXRechnung;
                    if(code.StartsWith("BR-",StringComparison.Ordinal) || code.StartsWith("PEPPOL-",StringComparison.Ordinal)) return AreaEn16931;
                    return AreaXRechnung;
                }
                if(!isRestrictedHybrid && (code.StartsWith("BR-",StringComparison.Ordinal) || code.StartsWith("PEPPOL-",StringComparison.Ordinal)))
                    return AreaEn16931;
                return AreaHybridProfile;
            }
            if(code.StartsWith("BR-DE",StringComparison.Ordinal)) return AreaXRechnung;
            if(code.StartsWith("BR-",StringComparison.Ordinal)) return AreaEn16931;
            return AreaXRechnung;
        }

        internal static List<ValidationAreaSummary> Create(CheckReport report,bool isHybrid) {
            bool isRestricted=isHybrid && HybridXmlResult.IsRestrictedReport(report);
            bool isHybridXRechnung=isHybrid && IsHybridXRechnung(report);
            var list=new List<ValidationAreaSummary> {
                new ValidationAreaSummary(AreaXsd,ValidationAreaStatus.NotChecked),
                new ValidationAreaSummary(AreaEn16931,isRestricted ? ValidationAreaStatus.NotApplicable : ValidationAreaStatus.NotChecked),
                new ValidationAreaSummary(isHybrid && !isHybridXRechnung ? AreaHybridProfile : AreaXRechnung,ValidationAreaStatus.NotChecked),
                new ValidationAreaSummary(AreaPdfA,isHybrid ? ValidationAreaStatus.NotChecked : ValidationAreaStatus.NotApplicable),
                new ValidationAreaSummary(AreaHybridContainer,isHybrid ? ValidationAreaStatus.NotChecked : ValidationAreaStatus.NotApplicable)
            };
            var byName=new Dictionary<string,ValidationAreaSummary>(StringComparer.Ordinal);
            foreach(var item in list) byName[item.Name]=item;

            if(report!=null) {
                foreach(var finding in report.Findings) {
                    string areaName=AreaForFinding(finding,isHybrid,isRestricted,isHybridXRechnung);
                    ValidationAreaSummary area;
                    if(!byName.TryGetValue(areaName,out area)) continue;
                    switch(finding.GermanLevel) {
                        case "Fehler": area.Errors++;break;
                        case "Warnung": area.Warnings++;break;
                        default: area.Hints++;break;
                    }
                }
                bool xmlNotRun=report.Status==CheckStatus.NotChecked || report.Status==CheckStatus.Technical ||
                    (isHybrid && report.ContainerStatus.HasValue && report.ContainerStatus.Value!=CheckStatus.Valid);
                foreach(var area in list) {
                    if(area.Status==ValidationAreaStatus.NotApplicable) continue;
                    bool isContainerArea=area.Name==AreaPdfA || area.Name==AreaHybridContainer;
                    if(isContainerArea) {
                        if(report.Status==CheckStatus.NotChecked) {area.Status=ValidationAreaStatus.NotChecked;continue;}
                        if(report.ContainerStatus.HasValue) {
                            var cs=report.ContainerStatus.Value;
                            if(cs==CheckStatus.Valid) area.Status=area.Errors>0 ? ValidationAreaStatus.Failed : (area.Warnings>0 ? ValidationAreaStatus.Warnings : ValidationAreaStatus.Passed);
                            else if(cs==CheckStatus.Invalid) area.Status=ValidationAreaStatus.Failed;
                            else area.Status=ValidationAreaStatus.NotChecked;
                            continue;
                        }
                        if(report.Status==CheckStatus.Technical) {area.Status=ValidationAreaStatus.NotChecked;continue;}
                        if(report.Status==CheckStatus.Invalid && area.Errors==0) {area.Status=report.ErrorCount==0 ? ValidationAreaStatus.Failed : ValidationAreaStatus.NotChecked;continue;}
                    } else if(xmlNotRun) {
                        area.Status=ValidationAreaStatus.NotChecked;
                        continue;
                    }
                    if(area.Errors>0) area.Status=ValidationAreaStatus.Failed;
                    else if(area.Warnings>0) area.Status=ValidationAreaStatus.Warnings;
                    else if(report.Status==CheckStatus.Invalid && report.ErrorCount==0) area.Status=ValidationAreaStatus.Failed;
                    else area.Status=ValidationAreaStatus.Passed;
                }
            }
            return list;
        }
    }

    internal sealed class ValidationGroup {
        internal readonly string Name;
        internal int Errors,Warnings,Other;
        private ValidationGroup(string name) {Name=name;}
        private static string Label(ValidationFinding finding) {
            string code=finding.Rule;
            if(code.StartsWith("cvc-",StringComparison.Ordinal) || code.StartsWith("XSD",StringComparison.OrdinalIgnoreCase))
                return "XML-Schema";
            if(code.StartsWith("BR-",StringComparison.Ordinal)) {
                int end=code.LastIndexOf('-');
                string prefix=end>3 ? code.Substring(0,end) : "BR";
                switch(prefix) {
                    case "BR": return "Geschäftsregeln (BR)";
                    case "BR-CO": return "Summen und Berechnungen (BR-CO)";
                    case "BR-DE": return "Deutsche Zusatzregeln (BR-DE)";
                    case "BR-CL": return "Codelisten (BR-CL)";
                    case "BR-DEC": return "Nachkommastellen (BR-DEC)";
                    case "BR-S": return "Umsatzsteuer zum Normalsatz (BR-S)";
                }
            }
            return String.IsNullOrEmpty(finding.Scope) ? "Weitere Befunde" : finding.Scope;
        }
        internal static List<ValidationGroup> Create(IEnumerable<ValidationFinding> findings) {
            var groups=new SortedDictionary<string,ValidationGroup>(StringComparer.Ordinal);
            foreach(var finding in findings) {
                string name=Label(finding);
                ValidationGroup group;
                if(!groups.TryGetValue(name,out group)) groups[name]=group=new ValidationGroup(name);
                switch(finding.GermanLevel) {
                    case "Fehler": group.Errors++;break;
                    case "Warnung": group.Warnings++;break;
                    default: group.Other++;break;
                }
            }
            return new List<ValidationGroup>(groups.Values);
        }
    }

    internal static class ValidationCsv {
        private static string Cell(string input) {
            // Escaping quotes alone does not stop interpretation as a spreadsheet formula.
            // Collapse newlines/control characters first, then protect the leading token.
            var value=new StringBuilder();
            foreach(char c in input??"") {
                var category=Char.GetUnicodeCategory(c);
                value.Append(Char.IsControl(c) || category==UnicodeCategory.Format ||
                    category==UnicodeCategory.LineSeparator || category==UnicodeCategory.ParagraphSeparator ? ' ' : c);
            }
            string text=value.ToString();
            string start=text.TrimStart();
            if(start.Length!=0 && "=+-@".IndexOf(start[0])>=0) text="'"+text;
            return "\"" + text.Replace("\"","\"\"") + "\"";
        }
        private static void Row(StringBuilder output,params string[] columns) {
            for(int i=0;i<columns.Length;i++) {
                if(i!=0) output.Append(';');
                output.Append(Cell(columns[i]));
            }
            output.Append("\r\n");
        }
        internal static string Write(CheckReport report,IEnumerable<KeyValuePair<string,string>> fields) {
            var output=new StringBuilder();
            Row(output,"Zeilentyp","Schlüssel","Wert","Bereich","Regel-ID","Schweregrad (DE)","Schweregrad (Original)","XML-Position","Erläuterung (DE)","Originalmeldung");
            foreach(var field in fields) Row(output,"Bericht",field.Key,field.Value,"","","","","","","");
            Row(output,"Bericht","Status",report.Summary,"","","","","","","");
            Row(output,"Bericht","Prüfwerkzeug / Profil",report.Profile,"","","","","","","");
            Row(output,"Bericht","Anzahl",report.Counts,"","","","","","","");
            Row(output,"Bericht","Hinweis",CheckReport.Notice,"","","","","","","");
            if(report.Findings.Count==0)
                Row(output,"Bericht","Prüfdetails",report.Details,"","","","","","","");
            foreach(var finding in report.Findings)
                Row(output,"Befund","","",finding.Scope,finding.Rule,finding.GermanLevel,finding.Level,finding.Location,finding.Explanation,finding.Message);
            if(report.FindingsTruncated)
                Row(output,"Bericht","Exportgrenze","Nicht alle Meldungen konnten exportiert werden. Die Zählung umfasst weiterhin alle ausgegebenen Meldungen.","","","","","","","");
            return output.ToString();
        }
    }
}
