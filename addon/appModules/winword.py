# -*- coding: utf-8 -*-
"""
Add-on NVDA — Module d'application Microsoft Word (winword.exe)
Version: 0.3.2
Auteur: Mama Sene

Fonctionnalités :
  A. Annonce automatique des dialogues de confirmation (#32770 / NUIDialog).
  B. Annonce du changement d'état des cases à cocher Word.
     Word ne notifie JAMAIS NVDA lors d'un toggle. Le tree interceptor
     capture Espace AVANT nous. On utilise donc inputCore pour
     intercepter les touches APRÈS le tree interceptor.
"""

# ============================================================================
# IMPORTS
# ============================================================================
import time

from logHandler import log
import appModuleHandler
import ui
import api
import core
import controlTypes
import textInfos
import inputCore
import speech

try:
    import addonHandler
    addonHandler.initTranslation()
except Exception:
    pass

_LOG = "WORD_A11Y"
_DEDUP_SECONDS = 2.0
_DIALOG_CLASSES = frozenset({"#32770", "NUIDialog"})


# ============================================================================
# FONCTIONS UTILITAIRES
# ============================================================================

def _get_window_class(obj):
    try:
        return getattr(obj, "windowClassName", "") or ""
    except Exception:
        return ""


def _is_target_dialog(obj):
    return _get_window_class(obj) in _DIALOG_CLASSES


def _extract_static_texts(obj, _depth=0, _max_depth=3):
    texts = []
    seen = set()
    if _depth > _max_depth:
        return texts
    try:
        for child in obj.children:
            try:
                if child.role in (controlTypes.Role.STATICTEXT,
                                  controlTypes.Role.LABEL):
                    name = (child.name or "").strip()
                    if name and name not in seen:
                        texts.append(name)
                        seen.add(name)
                if _depth < _max_depth:
                    for t in _extract_static_texts(child, _depth + 1, _max_depth):
                        if t not in seen:
                            texts.append(t)
                            seen.add(t)
            except Exception:
                pass
    except Exception:
        pass
    return texts


def _is_checkbox(obj):
    try:
        return obj and obj.role == controlTypes.Role.CHECKBOX
    except Exception:
        return False


def _safe_name(obj):
    try:
        return (getattr(obj, "name", "") or "").strip()
    except Exception:
        return ""


def _safe_location(obj):
    try:
        location = getattr(obj, "location", None)
        if not location:
            return None
        return (
            int(getattr(location, "left", 0)),
            int(getattr(location, "top", 0)),
            int(getattr(location, "width", 0)),
            int(getattr(location, "height", 0)),
        )
    except Exception:
        return None


def _checkbox_key(obj):
    return (
        _get_window_class(obj),
        getattr(obj, "windowHandle", None),
        getattr(obj, "windowControlID", None),
        _safe_name(obj),
    )


def _checkbox_state_key(obj):
    """Clé étendue pour _checkboxStates : ajoute la position écran à _checkbox_key.
    Évite les collisions entre cases homonymes situées à des positions différentes
    (même nom vide, même handle) sans modifier la logique de matching existante."""
    return _checkbox_key(obj) + (_safe_location(obj),)


def _checkbox_keys_match(expected_key, candidate_key):
    if not expected_key or not candidate_key:
        return False
    if expected_key == candidate_key:
        return True

    exp_class, exp_handle, exp_control_id, exp_name = expected_key
    cur_class, cur_handle, cur_control_id, cur_name = candidate_key

    if exp_handle and cur_handle and exp_handle == cur_handle:
        if exp_control_id and cur_control_id and exp_control_id == cur_control_id:
            return True
        if exp_name and cur_name and exp_name == cur_name:
            return True
    if exp_name and cur_name and exp_name == cur_name and exp_class == cur_class:
        return True
    return False


def _gesture_has_main_key(gesture, keys):
    try:
        identifiers = getattr(gesture, "identifiers", []) or []
    except Exception:
        identifiers = []

    keys = {key.lower() for key in keys}
    for identifier in identifiers:
        try:
            normalized = identifier.lower()
            _, key_part = normalized.split(":", 1)
        except ValueError:
            key_part = str(identifier).lower()
        parts = [part.strip() for part in key_part.split("+") if part.strip()]
        # Exclure les gestes avec modificateur NVDA.
        # Ex : NVDA+Espace bascule mode focus/navigation — ne pas intercepter.
        if "nvda" in parts:
            continue
        if any(part in keys for part in parts):
            return True
    return False


def _suppress_gesture_echo(gesture):
    for attr, value in (
        ("shouldReportAsCommand", False),
        ("reportExtra", False),
        ("speechEffectWhenExecuted", None),
    ):
        try:
            setattr(gesture, attr, value)
        except Exception:
            pass


def _iter_checkbox_candidates(obj, *, parent_depth=3, child_depth=2):
    seen = set()

    def _yield(candidate):
        if not candidate:
            return
        marker = id(candidate)
        if marker in seen:
            return
        seen.add(marker)
        yield candidate

    stack = [(obj, 0, "self")]
    while stack:
        current, depth, relation = stack.pop(0)
        for candidate in _yield(current):
            yield candidate

        if relation in ("self", "parent") and depth < parent_depth:
            try:
                parent = getattr(current, "parent", None)
            except Exception:
                parent = None
            if parent:
                stack.append((parent, depth + 1, "parent"))

        if relation in ("self", "child") and depth < child_depth:
            try:
                children = list(getattr(current, "children", []) or [])
            except Exception:
                children = []
            for child in children[:8]:
                stack.append((child, depth + 1, "child"))


def _get_checkbox_at_caret():
    """
    Récupère l'objet case à cocher au curseur virtuel.

    En mode parcours Word, le focus système est le document (_WwG).
    Le tree interceptor connaît la position du curseur virtuel.
    """
    try:
        focus = api.getFocusObject()
        if not focus:
            return None
        ti = getattr(focus, 'treeInterceptor', None)
        if not ti:
            return None
        info = ti.makeTextInfo(textInfos.POSITION_CARET)
        obj = info.NVDAObjectAtStart
        if _is_checkbox(obj):
            return obj
    except Exception as e:
        log.debug(f"{_LOG}: _get_checkbox_at_caret: {e}")
    return None


def _find_active_checkbox():
    """
    Cherche la case active via plusieurs points d'entrée NVDA.

    Word expose parfois la case à cocher via le focus direct, parfois
    via l'objet navigateur, parfois seulement via le caret virtuel.
    """
    sources = (
        ("focus", api.getFocusObject()),
        ("nav", api.getNavigatorObject()),
        ("caret", _get_checkbox_at_caret()),
    )
    seen_keys = set()
    for source_name, source_obj in sources:
        if not source_obj:
            continue
        for candidate in _iter_checkbox_candidates(source_obj):
            if not _is_checkbox(candidate):
                continue
            key = _checkbox_key(candidate)
            if key in seen_keys:
                continue
            seen_keys.add(key)
            return candidate, source_name
    return None, None


def _get_recent_checkbox_memory(memory, max_age=3.0):
    if not memory:
        return None, None
    if (time.time() - memory.get("seenAt", 0)) > max_age:
        return None, None
    checkbox = memory.get("obj")
    if not _is_checkbox(checkbox):
        return None, None
    return checkbox, memory.get("source")


# ============================================================================
# CLASSE APPMODULE
# ============================================================================

class AppModule(appModuleHandler.AppModule):

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._lastDialogMessage = ""
        self._announcedDialogs = {}
        self._inputCapture = None
        # Fonctionnalité B : suivi des checkboxes
        self._lastCheckboxAnnounce = (0, None, None)  # (timestamp, key, état)
        self._checkboxStates = {}  # key -> (timestamp, état)
        self._lastResolvedCheckbox = None
        self._pendingCheckboxToggle = None
        log.info(f"{_LOG}: AppModule v0.3.2 chargé")

    def terminate(self):
        """Nettoyer le capture handler à la fermeture."""
        self._removeInputCapture()
        super().terminate()

    # ========================================================================
    # OVERLAY — SUIVI DES CHECKBOXES
    # ========================================================================

    def chooseNVDAObjectOverlayClasses(self, obj, clsList):
        """
        Détecte quand NVDA crée un objet CHECKBOX.

        On profite de cette création pour mémoriser la dernière case
        pertinente, ce qui aide quand Word tarde à stabiliser l'arbre
        accessible juste après la frappe.
        """
        if _is_checkbox(obj):
            self._rememberCheckbox(obj, "overlay")

    # ========================================================================
    # INPUT CAPTURE — Intercepter les touches GLOBALEMENT
    # ========================================================================

    def _installInputCapture(self):
        """
        Installe un capture handler sur inputCore.

        inputCore.decide_executeGesture est appelé AVANT tout
        traitement de geste (avant tree interceptor, scripts, etc).
        C'est le seul moyen d'intercepter Espace en mode parcours.
        """
        if self._inputCapture:
            return  # déjà installé

        def _onInputGesture(gesture):
            """
            Callback inputCore : appelé pour CHAQUE geste.
            Retourne True pour laisser passer, False pour bloquer.
            On ne bloque jamais — on observe seulement.
            """
            is_toggle_gesture = _gesture_has_main_key(
                gesture,
                {"space", "enter", "numpadenter"},
            )

            if is_toggle_gesture:
                # Gate : éviter la traversée complète hors contexte checkbox.
                # On ne cherche que si la mémoire est fraîche (< 5 s)
                # ou si le caret pointe déjà sur une case.
                _mem = self._lastResolvedCheckbox
                _mem_fresh = _mem and (time.time() - _mem.get("seenAt", 0)) < 5.0
                if not _mem_fresh and not _get_checkbox_at_caret():
                    return True

                checkbox, source = _find_active_checkbox()
                if not checkbox:
                    checkbox, source = _get_recent_checkbox_memory(
                        self._lastResolvedCheckbox,
                    )
                if checkbox:
                    self._rememberCheckbox(checkbox, source)
                    _suppress_gesture_echo(gesture)
                    # Couper immédiatement la parole (supprime "espace" ou toute
                    # annonce en cours) avant de lancer notre propre annonce.
                    try:
                        speech.cancelSpeech()
                    except Exception:
                        pass
                    self._queueCheckboxToggleAnnouncement(checkbox, source)

            return True  # TOUJOURS laisser passer

        self._inputCapture = _onInputGesture
        inputCore.decide_executeGesture.register(self._inputCapture)
        log.info(f"{_LOG}: Input capture installé")

    def _removeInputCapture(self):
        """Retire le capture handler."""
        if self._inputCapture:
            try:
                inputCore.decide_executeGesture.unregister(self._inputCapture)
            except Exception:
                pass
            self._inputCapture = None

    # ========================================================================
    # FONCTIONNALITÉ A — DIALOGUES DE CONFIRMATION
    # ========================================================================

    def _announce_messagebox(self, dialog_obj, event_name):
        now = time.time()
        handle = getattr(dialog_obj, "windowHandle", None)
        if handle and handle in self._announcedDialogs:
            if (now - self._announcedDialogs[handle]) < _DEDUP_SECONDS:
                return False

        texts = _extract_static_texts(dialog_obj)
        dialog_name = (getattr(dialog_obj, "name", "") or "").strip().lower()
        if dialog_name and texts:
            texts = [t for t in texts if t.strip().lower() != dialog_name]
        button_names = {"ok", "annuler", "cancel", "oui", "non", "yes", "no"}
        if texts:
            texts = [t for t in texts if t.strip().lower() not in button_names]

        message = " ".join(texts) if texts else ""
        if not message:
            fallback = (getattr(dialog_obj, "name", "") or "").strip()
            message = fallback if fallback else ""
        if not message:
            return False

        log.info(f"{_LOG}: [{event_name}] {message!r}")
        ui.message(message)

        self._lastDialogMessage = message
        if handle:
            self._announcedDialogs[handle] = now
            self._announcedDialogs = {
                h: t for h, t in self._announcedDialogs.items()
                if (now - t) < _DEDUP_SECONDS * 5
            }
        return True

    # ========================================================================
    # ÉVÉNEMENTS
    # ========================================================================

    def event_alert(self, obj, nextHandler):
        if _is_target_dialog(obj):
            self._announce_messagebox(obj, "alert")
        nextHandler()

    def event_foreground(self, obj, nextHandler):
        if _is_target_dialog(obj):
            self._announce_messagebox(obj, "foreground")
        nextHandler()

    def event_gainFocus(self, obj, nextHandler):
        # Fonctionnalité A : boutons dans les dialogues
        if obj.role == controlTypes.Role.BUTTON:
            dialog_obj = self._find_parent_dialog(obj)
            if dialog_obj:
                self._announce_messagebox(dialog_obj, "focus")

        # Fonctionnalité B : installer le capture partout dans Word
        self._installInputCapture()
        if _is_checkbox(obj):
            self._rememberCheckbox(obj, "focus")

        nextHandler()

    # ========================================================================
    # FONCTIONNALITÉ B — CASES À COCHER
    # ========================================================================

    def _rememberCheckbox(self, checkbox, source):
        self._lastResolvedCheckbox = {
            "obj": checkbox,
            "name": _safe_name(checkbox),
            "state": controlTypes.State.CHECKED in getattr(checkbox, "states", set()),
            "source": source,
            "seenAt": time.time(),
        }

    def _resolveCheckboxForPending(self, pendingToggle):
        expected_key = pendingToggle.get("checkboxKey")
        checkbox, source = _find_active_checkbox()
        if checkbox:
            self._rememberCheckbox(checkbox, source)
            candidate_key = _checkbox_key(checkbox)
            if not expected_key or _checkbox_keys_match(expected_key, candidate_key):
                return checkbox, source

        fallback = self._lastResolvedCheckbox
        if not fallback:
            return None, None
        if (time.time() - fallback.get("seenAt", 0)) > 3.0:
            return None, None
        checkbox = fallback.get("obj")
        if not _is_checkbox(checkbox):
            return None, None
        candidate_key = _checkbox_key(checkbox)
        if expected_key and not _checkbox_keys_match(expected_key, candidate_key):
            return None, None
        return checkbox, fallback.get("source")

    def _queueCheckboxToggleAnnouncement(self, checkbox, source):
        checkbox_key = _checkbox_key(checkbox)
        state_key = _checkbox_state_key(checkbox)
        observed_state = controlTypes.State.CHECKED in getattr(checkbox, "states", set())
        before_state = observed_state
        remembered = self._checkboxStates.get(state_key)
        # state_key inclut la position écran → pas de collision entre cases homonymes.
        # La fenêtre de 10 s couvre les cas où Word ne met jamais à jour l'arbre
        # (bug connu) : la mémoire reste la seule source fiable du vrai état.
        if remembered and (time.time() - remembered[0]) < 10.0:
            before_state = remembered[1]
        self._pendingCheckboxToggle = {
            "createdAt": time.time(),
            "checkboxKey": checkbox_key,
            "stateKey": state_key,
            "name": _safe_name(checkbox),
            "beforeState": before_state,
            "expectedState": not before_state,
            "announced": False,
            "source": source,
        }
        self._rememberCheckbox(checkbox, source)

        # Annonce immédiate optimiste : delay=0 + is_final=True → annonce expected_state
        # sans attendre que Word mette à jour l'arbre accessible.
        # Les deux tentatives suivantes confirment l'état réel ; elles restent
        # silencieuses si l'annonce optimiste a déjà eu lieu (announced=True).
        core.callLater(0, self._announceCheckboxToggle, self._pendingCheckboxToggle, True)
        core.callLater(60, self._announceCheckboxToggle, self._pendingCheckboxToggle, False)
        core.callLater(200, self._announceCheckboxToggle, self._pendingCheckboxToggle, True)

    def _announceCheckboxToggle(self, pendingToggle, is_final=False):
        """
        Vérifie si l'état d'une case a effectivement changé.

        Word met parfois du temps à stabiliser l'arbre accessible après
        une frappe. On relit donc plusieurs fois et on annonce dès que
        le changement est visible.
        """
        try:
            current_pending = self._pendingCheckboxToggle
            if not current_pending or pendingToggle is not current_pending:
                return
            if current_pending.get("announced"):
                return

            before_state = current_pending.get("beforeState")
            expected_state = current_pending.get("expectedState")

            cb, source = self._resolveCheckboxForPending(current_pending)

            # checkbox_key : depuis l'objet live si disponible, sinon depuis la mémoire.
            confirmed_state = None
            checkbox_key = current_pending.get("checkboxKey")

            if cb:
                cb_key = _checkbox_key(cb)
                if checkbox_key and not _checkbox_keys_match(checkbox_key, cb_key):
                    return
                checkbox_key = cb_key
                is_checked = controlTypes.State.CHECKED in cb.states
                self._rememberCheckbox(cb, source)
                if expected_state is not None and is_checked == expected_state:
                    confirmed_state = is_checked
                elif before_state is not None and is_checked != before_state:
                    confirmed_state = is_checked

            # Pas encore confirmé : attendre la prochaine tentative.
            # Au dernier essai (is_final), Word n'a pas mis à jour l'arbre accessible
            # dans le délai imparti — on annonce l'état attendu si on a une base mémorisée
            # fiable (expected_state issu de before_state lui-même confirmé).
            # On n'utilise PAS is_checked seul : ce serait annoncer sans preuve de changement.
            if confirmed_state is None:
                if not is_final or expected_state is None:
                    return
                confirmed_state = expected_state

            now = time.time()
            announced_state = confirmed_state

            state_text = _("coché") if announced_state else _("non coché")

            last_time, last_key, last_state = self._lastCheckboxAnnounce
            if (
                last_key == checkbox_key
                and last_state == announced_state
                and (now - last_time) < 0.25
            ):
                return

            cb_name = _safe_name(cb) if cb else current_pending.get("name") or "(sans nom)"
            log.info(
                f"{_LOG}: [checkbox:{source}] "
                f"{cb_name} → {state_text}"
            )
            try:
                speech.cancelSpeech()
            except Exception:
                pass
            ui.message(state_text)
            self._lastCheckboxAnnounce = (now, checkbox_key, announced_state)
            state_key = current_pending.get("stateKey") or checkbox_key
            self._checkboxStates[state_key] = (now, announced_state)
            # Purge : au-delà de 30 entrées, supprimer celles de plus de 60 s.
            if len(self._checkboxStates) > 30:
                self._checkboxStates = {
                    k: v for k, v in self._checkboxStates.items()
                    if (now - v[0]) < 60.0
                }
            current_pending["announced"] = True

        except Exception as e:
            log.debug(f"{_LOG}: [checkbox] Erreur: {e}")

    # ========================================================================
    # RECHERCHE DU DIALOGUE PARENT
    # ========================================================================

    def _find_parent_dialog(self, obj):
        current = obj
        for _ in range(5):
            try:
                parent = current.parent
                if not parent:
                    break
                if _get_window_class(parent) in _DIALOG_CLASSES:
                    return parent
                current = parent
            except Exception:
                break
        return None

    # ========================================================================
    # COMMANDES
    # ========================================================================

    def script_rereadDialogMessage(self, gesture):
        if self._lastDialogMessage:
            ui.message(self._lastDialogMessage)
        else:
            ui.message(_("Aucun message de dialogue mémorisé"))

    script_rereadDialogMessage.__doc__ = "Relire le dernier message de dialogue Word"
    script_rereadDialogMessage.category = "Word Accessibility"

    def script_debugCurrentElement(self, gesture):
        """Debug : focus, navigateur, checkbox active."""
        focus = api.getFocusObject()
        nav = api.getNavigatorObject()

        lines = []
        if focus:
            lines.append(
                f"FOCUS: {focus.name or '(vide)'}, "
                f"rôle={focus.role}, "
                f"classe={_get_window_class(focus)}"
            )
        if nav:
            lines.append(
                f"NAV: {nav.name or '(vide)'}, "
                f"rôle={nav.role}"
            )

        cb, source = _find_active_checkbox()
        if cb:
            lines.append(
                f"CHECKBOX[{source}]: rôle={cb.role}, "
                f"états={cb.states}, "
                f"checked={controlTypes.State.CHECKED in cb.states}"
            )
        else:
            lines.append("CHECKBOX: introuvable")

        if self._lastResolvedCheckbox:
            lines.append(
                f"LAST: source={self._lastResolvedCheckbox.get('source')}, "
                f"checked={self._lastResolvedCheckbox.get('state')}, "
                f"name={self._lastResolvedCheckbox.get('name') or '(vide)'}"
            )

        lines.append(
            f"Capture: {'oui' if self._inputCapture else 'non'}"
        )

        report = " | ".join(lines)
        log.info(f"{_LOG}: DEBUG: {report}")
        ui.message(report)

    script_debugCurrentElement.__doc__ = "Inspecter l'élément courant (debug)"
    script_debugCurrentElement.category = "Word Accessibility"

    # ========================================================================
    # RACCOURCIS CLAVIER
    # ========================================================================

    __gestures = {
        "kb:NVDA+shift+r": "rereadDialogMessage",
        "kb:NVDA+shift+f12": "debugCurrentElement",
    }
