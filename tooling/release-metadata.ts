import { release } from './release-version';

const prerelease = process.env.RELEASE_PRERELEASE;
if (prerelease && (prerelease === 'true') !== (release.channel !== 'stable')) {
  throw new Error('GitHub prerelease status must agree with the release tag.');
}
for (const [key, value] of Object.entries(release))
  console.log(`${key}=${value}`);
