# PS Automation plugins for Claude Code

A Claude Code plugin marketplace from Cision Professional Services.

| Plugin | What it adds |
|---|---|
| `ps-data-connector` | The **PS Data Connector**, an MCP server for Brandwatch Consumer Research (BCR): projects, queries, mentions, metrics and charts. |

The plugin points Claude Code at the hosted server (`https://mcp.mward.io/bcr`) and adds two skills:

| Skill | Starts when you | You get |
|---|---|---|
| `report-recipes` | Ask to build or set up a report recipe or a recurring report, ask to run the recipe for a client or period, attach a `.recipe.json` file, or ask for a War Room report | Your own report deck filled for the new period from its recipe file: native chart data, tables, KPI tiles and section text. A War Room report fills the skill's bundled template, so nothing needs uploading |
| `bcr-brand-query` | Name the skill, or ask for help building a "brand query" | One saved brand-monitoring query built to a numbered standard, with Relevance and Core/Broad Recall QA |

In Claude Code they are also slash commands: `/ps-data-connector:report-recipes` and `/ps-data-connector:bcr-brand-query`. `report-recipes` runs Python 3 with `python-pptx` and `openpyxl` (`pip install python-pptx openpyxl`).

## Install

In Claude Code, add the marketplace, then install the plugin:

```
/plugin marketplace add mwardio/ps-automation
/plugin install ps-data-connector@ps-automation
```

Or from a shell:

```bash
claude plugin marketplace add mwardio/ps-automation
claude plugin install ps-data-connector@ps-automation
```

Both install at user scope, so the connector is available in every project. To share it with a repository's collaborators instead, add `--scope project` to the install command.

Run `/reload-plugins` (or restart Claude Code) to load it.

## Sign in

The first time the connector is used, Claude Code marks it as needing authentication:

1. Run `/mcp`.
2. Select **plugin:ps-data-connector:bcr** and choose **Authenticate**.
3. Sign in with your BCR login in the browser window that opens.

Access is limited to approved BCR users. If sign-in is refused, ask Cision Professional Services for access.

## Update and remove

Third-party marketplaces don't auto-update by default. To pick up changes:

```
/plugin marketplace update ps-automation
```

Turn on auto-update in `/plugin` > **Marketplaces** > `ps-automation`.

To remove:

```
/plugin uninstall ps-data-connector@ps-automation
/plugin marketplace remove ps-automation
```

## claude.ai and the Claude desktop app

The same marketplace works there, on any paid plan:

1. Open **Customize > Plugins**, choose **Add > Add marketplace**, and enter `mwardio/ps-automation`.
2. Add the **PS Data Connector** plugin from it.
3. Open the plugin's **Connectors** tab. Adding a plugin doesn't add or sign in to its connector: add the connector there, then connect it and sign in with your BCR login.

The skills load whether or not the connector is connected, but they need it to do anything. Plugins added there are saved to your claude.ai account and also appear in Claude Code when you sign in with the same account.
