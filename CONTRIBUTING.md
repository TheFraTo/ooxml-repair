# Contributing

The most useful contribution is a file that Office refuses and this tool does not, or the other way round.

## Report a file

Please say which program wrote the file, what Office says, and the version of Office. **Do not attach confidential documents**: issues are public. Make a small file with invented content that shows the same problem, or paste the few lines of XML that matter.

## Work on the code

```console
$ npm install
$ npm run check   # types, build, tests
```

The tests need no Office. They use `@xarsh/ooxml-validator`, which contains Microsoft's Open XML SDK, as a second opinion on every repair.

| | |
| --- | --- |
| `src/zip.ts`, `src/xml.ts` | Reading and writing. The XML parser accepts broken XML and lists what it had to correct |
| `src/package.ts` | Parts, relationships, content types |
| `src/rules/` | One generator for each kind of defect. It yields findings, each with the code that repairs it |
| `src/engine.ts` | Runs the rules, in order, until nothing changes |
| `src/generated/` | Schema tables, made by `scripts/generate-schema.mjs`. Do not edit |

### Add a rule

1. Add a case to `CASES` in `test/repair.test.ts`: take a healthy file, damage it, name the rule. Run it and see it fail.
2. Write the rule and add it to `RULES` in `src/engine.ts`.
3. The test then checks that the defect is found, that the repair works, that a second run finds nothing more to do, and that the SDK has no new complaint.

What a rule must respect:

- **No false alarms.** Office writes odd things itself. If a healthy file gets an `error`, the rule is wrong.
- **Do not invent content.** If the right repair is a guess, set `lossless: false`. If it would be a wild guess, set `fix: null` and leave it to a human.
- **Stay linear.** A file can hold a hundred thousand of anything. No search inside a loop over the same list; see `test/hostile.test.ts`.
- **No dependencies** at run time.
- Never commit a real document. Test files hold invented content only.
