import { expect } from "chai"
import * as converter from "../src/index.ts"

const roundTripTest = (biblatex) => {
    // Parse BibLaTeX to BiblioJSON
    const parsed = converter.parse(biblatex)
    // Convert to CSL
    const cslExporter = new converter.CSLExporter(parsed.entries, null, {
        useEntryKeys: true,
    })
    const csl = cslExporter.parse()
    // Convert back to BiblioJSON
    const backToParsed = converter.parseCSL(csl)
    // Convert both to BibLaTeX for comparison
    const bibExporter1 = new converter.BibLatexExporter(parsed.entries)
    const bib1 = bibExporter1.parse()

    const bibExporter2 = new converter.BibLatexExporter(backToParsed)

    const bib2 = bibExporter2.parse()

    return [bib1, bib2]
}

describe("Round-trip conversion tests", () => {
    it("should preserve basic entry data", () => {
        const biblatex = `@article{test,
            author = {John Doe},
            title = {{{Test Article}}},
            journal = {{{Test Journal}}},
            year = {2020}
        }`

        const [bib1, bib2] = roundTripTest(biblatex)
        expect(bib2).to.equal(bib1)
    })

    it("should preserve rich text formatting", () => {
        const biblatex = `@article{test,
            author = {John Doe},
            title = {{\\textit{Formatted} \\textbf{Title}}},
            journal = {{Test Journal}},
            year = {2020}
        }`

        const [bib1, bib2] = roundTripTest(biblatex)
        expect(bib2).to.equal(bib1)
    })

    it("should preserve date range entry data", () => {
        const biblatex = `@book{bookentry,
            author = {John Doe},
            title = {{{Test Article}}},
            publisher = {{{New World Publishers}}},
            year = {2014-2020}
        }`

        const [bib1, bib2] = roundTripTest(biblatex)
        expect(bib2).to.equal(bib1)
    })

    it("should preserve literal escaped braces without extra spaces", () => {
        const biblatex = String.raw`@misc{k, title={\{001\}-planes (set \{x\})}}`
        const db1 = new converter.BibLatexParser(biblatex).parse().entries
        expect(
            db1[1].fields.title.map((n: { text: string }) => n.text).join(""),
        ).to.equal("{001}-planes (set {x})")

        const exported = new converter.BibLatexExporter(db1).parse()
        expect(exported).to.equal(
            "@misc{k,\ntitle = {\\{001\\}-planes (set \\{x\\})}\n}",
        )

        const db2 = new converter.BibLatexParser(exported).parse().entries
        expect(
            db2[1].fields.title.map((n: { text: string }) => n.text).join(""),
        ).to.equal("{001}-planes (set {x})")
    })
    // Add more round-trip tests as needed
})
