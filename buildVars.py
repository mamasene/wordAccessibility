# Change this file instead of sconstruct or manifest files, whenever possible.
from site_scons.site_tools.NVDATool.typings import AddonInfo, BrailleTables, SymbolDictionaries, SpeechDictionaries

# which returns whatever is given to it as an argument.
from site_scons.site_tools.NVDATool.utils import _

# Add-on information variables
addon_info = AddonInfo(
	# add-on Name/identifier, internal for NVDA
	addon_name="wordAccessibility",
	# Add-on summary/title, usually the user visible name of the add-on
	# Translators: Summary/title for this add-on
	# to be shown on installation and add-on information found in add-on store
	addon_summary=_("Word Accessibility"),
	# Add-on description
	# Translators: Long description to be shown for this add-on on add-on information from add-on store
	addon_description=_("""Améliore l'accessibilité de Microsoft Word avec NVDA.
Annonce automatique des boîtes de dialogue Rechercher/Remplacer,
commande de relecture du dernier message de dialogue."""),
	# version
	addon_version="0.2.0",
	# Brief changelog for this version
	# Translators: what's new content for the add-on version to be shown in the add-on store
	addon_changelog=_("""0.2.0:
- Reconstruction propre du projet
- Annonce des dialogues Rechercher/Remplacer
- Commande de relecture (NVDA+Shift+R)"""),
	# Author(s)
	addon_author="Mama Sene",
	# URL for the add-on documentation support
	addon_url=None,
	# URL for the add-on repository where the source code can be found
	addon_sourceURL=None,
	# Documentation file name
	addon_docFileName="readme.html",
	# Minimum NVDA version supported (e.g. "2019.3.0", minor version is optional)
	addon_minimumNVDAVersion="2023.1",
	# Last NVDA version supported/tested (e.g. "2024.4.0", ideally more recent than minimum version)
	addon_lastTestedNVDAVersion="2025.3",
	# Add-on update channel (default is None, denoting stable releases,
	# and for development releases, use "dev".)
	# Do not change unless you know what you are doing!
	addon_updateChannel=None,
	# Add-on license such as GPL 2
	addon_license="GPL v2",
	# URL for the license document the ad-on is licensed under
	addon_licenseURL=None,
)

# https://scons.org/doc/production/HTML/scons-user/apd.html
pythonSources: list[str] = ["addon/appModules/winword.py"]

# Files that contain strings for translation. Usually your python sources
i18nSources: list[str] = pythonSources + ["buildVars.py"]

# or use glob expressions.
excludedFiles: list[str] = []

# You must also edit .gitignore file to specify base language files to be ignored.
baseLanguage: str = "en"

# e.g. "markdown.extensions.tables" to add tables.
markdownExtensions: list[str] = []

# input (shown in input table list).
brailleTables: BrailleTables = {}

# mandatory (True when always enabled, False when not).
symbolDictionaries: SymbolDictionaries = {}

# mandatory (True when always enabled, False when not).
speechDictionaries: SpeechDictionaries = {}
