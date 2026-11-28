## Summary

<!-- What does this change and why? Link the issue it fixes, e.g. "Fixes #123". -->

## Test plan

<!-- How did you check it works? Commands run, files opened, screenshots for UI changes. -->

## Checklist

- [ ] PR title follows [Conventional Commits](https://www.conventionalcommits.org/) (e.g. `feat(writer): ...`)
- [ ] `npm run check` passes locally
- [ ] Tests added or updated (`*.test.ts` next to the code)
- [ ] No OOXML is dropped on save (unknown content is preserved), if this touches file formats
- [ ] New dependencies are permissively licensed and `npm run licenses` passes
- [ ] Docs updated if behaviour or setup changed
