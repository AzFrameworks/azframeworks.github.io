# Secure Azure Tenant Starter Kit

Source for https://azframeworks.github.io, the overview site for the Secure Azure Tenant Starter Kit by AzFrameworks.

A private project to help organizations increase their security, built from public Microsoft sources. Not an official Microsoft publication.

## Site Structure

| Path | Page |
|---|---|
| `/` | Hub: the 60-day roadmap, six workstreams, roadmap, licensing, operating model |
| `/conditional-access/` | Secure Conditional Access Baseline ([CAPolicyFramework](https://github.com/AzFrameworks/CAPolicyFramework)) |
| `/privileged-access/` | Privileged Access Workstations, with the baseline conversion scripts in `/privileged-access/scripts/` |
| `/app-protection/` | Intune App Protection ([AppProtection](https://github.com/AzFrameworks/AppProtection)) |
| `/purview/` | Secure Purview Baseline ([SecurePurviewBaseline](https://github.com/AzFrameworks/SecurePurviewBaseline)) |
| `/defender-xdr/` | Defender XDR and Attack Disruption ([SecureTenantKit](https://github.com/AzFrameworks/SecureTenantKit)) |

Every page is a single self-contained HTML file with no external assets. Each page shows one section at a time as tabs, with a shared bar at the top for moving between kits and previous/next buttons at the end of every section.

## Publishing

1. Upload the folders and files to the `main` branch, keeping the folder structure.
2. Keep the empty `.nojekyll` file in the root.
3. Settings > Pages > Deploy from a branch > `main` / root.
