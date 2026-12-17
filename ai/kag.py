from __future__ import annotations

import json
import re
import time
from collections import defaultdict
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Set

from .chunking import Chunk, Document
from .ollama_client import OllamaClient, OllamaUnavailable

RELATIONS = {
    "manages": {"en": "manages", "pt": "gerencia"},
    "installs": {"en": "installs", "pt": "instala"},
    "belongs_to": {"en": "belongs to", "pt": "pertence a"},
    "depends_on": {"en": "depends on", "pt": "depende de"},
    "configures": {"en": "configures", "pt": "configura"},
    "defines": {"en": "defines", "pt": "define"},
    "located_in": {"en": "is configured in", "pt": "está configurado em"},
    "type_of": {"en": "is a", "pt": "é um"},
    "related_to": {"en": "is related to", "pt": "está relacionado a"},
    "runs_on": {"en": "runs on", "pt": "executa em"},
}

TYPE_LABELS = {
    "command": {"en": "command", "pt": "comando"},
    "package": {"en": "package", "pt": "pacote"},
    "service": {"en": "service", "pt": "serviço"},
    "path": {"en": "file path", "pt": "caminho"},
    "file": {"en": "file", "pt": "arquivo"},
    "protocol": {"en": "protocol", "pt": "protocolo"},
    "concept": {"en": "concept", "pt": "conceito"},
    "option": {"en": "option", "pt": "opção"},
    "port": {"en": "port", "pt": "porta"},
}

COMMAND_WHITELIST = {
    "systemctl", "journalctl", "dnf", "yum", "apt", "ssh", "scp", "sftp", "ssh-keygen",
    "tar", "gzip", "gunzip", "chmod", "chown", "chgrp", "useradd", "usermod", "userdel",
    "groupadd", "groupdel", "passwd", "sudo", "su", "firewall-cmd", "nftables", "iptables",
    "nmcli", "ip", "ss", "netstat", "ping", "curl", "wget", "rsync", "crontab", "at",
    "ps", "top", "kill", "pkill", "nice", "renice", "df", "du", "mount", "umount", "fdisk",
    "parted", "lvm", "vgcreate", "lvcreate", "mkfs", "fsck", "find", "grep", "awk", "sed",
    "vim", "vi", "nano", "echo", "cat", "less", "more", "head", "tail", "ls", "cp", "mv",
    "rm", "mkdir", "rmdir", "ln", "touch", "which", "whereis", "man", "info", "history",
    "alias", "export", "source", "bash", "sh", "exit", "env", "printenv", "set", "unset",
    "gsql", "gs_ctl", "gs_guc", "gs_dump", "gs_restore", "gs_expand", "mysql", "redis-cli",
    "nginx", "httpd", "apachectl", "smb", "smbclient", "smbpasswd", "nfs", "exportfs",
    "hostnamectl", "timedatectl", "localectl", "loginctl", "sysctl", "modprobe", "lsmod",
    "openssl", "sestatus", "getenforce", "setenforce", "semanage", "restorecon",
}

_SERVICE_NAMES = {
    "sshd", "ssh", "nginx", "httpd", "firewalld", "mariadb", "mysqld",
    "postgresql", "redis", "smb", "smbd", "nfs", "nfs-server", "networkmanager",
    "gaussdb", "vsftpd", "dhcpd", "named", "chronyd", "ntpd", "docker",
    "rsyslog", "crond", "atd", "auditd", "dbus", "polkit", "systemd-journald",
    "gsql", "xinetd", "telnet", "ftpd", "snmpd", "nginx-ingress",
}
_SERVICE_WORD_RE = re.compile(
    r"\b([a-z0-9@._-]{3,24})\s+(?:service|daemon)\b", re.IGNORECASE
)
_UNIT_RE = re.compile(r"\b([a-z0-9@._-]+\.(?:service|socket|timer|target|mount))\b")
_PATH_RE = re.compile(r"(?<![\w])(/(?:etc|var|usr|opt|home|root|tmp|srv|run)/[A-Za-z0-9_./-]{2,})")
_PKG_RE = re.compile(r"\b((?:openssh|httpd|nginx|mariadb|mysql|redis|openstack|kubernetes|kernel|systemd|docker|podman|postgresql|gauss|samba|nfs|vsftpd|php|python3|gcc|git|vim|bash|tar|rsync|chrony|ntp|firewalld|NetworkManager)[a-z0-9._-]*)\b")
_CMD_LINE_RE = re.compile(
    r"^[>$#\s]{0,6}(?:sudo\s+)?([a-z][a-z0-9._-]{1,24})\s+([^\n]{3,120})$"
)
_WEAK_HEADS = {
    "powerful", "new", "same", "ordinary", "good", "better", "best", "different",
    "important", "common", "special", "main", "key", "basic", "simple", "complex",
    "large", "small", "high", "low", "first", "second", "last", "most", "more",
    "less", "very", "quite", "such", "other", "another", "old", "great", "big",
    "little", "own", "right", "wrong", "able", "unable", "used", "useful",
    "useless", "general", "particular", "specific", "certain", "similar",
    "kind", "type", "sort", "part", "set", "number", "lot", "group", "way",
    "thing", "things", "process", "result", "example", "case", "version",
    "tool", "command", "file", "directory", "protocol", "interface", "rewrite",
    "multi", "full", "standard", "official", "default", "existing", "following",
}
_PLACEHOLDER_NAMES = {
    "name", "unit", "example", "foo", "bar", "baz", "test", "service", "servico",
    "your", "my", "some", "example-service", "unit-name", "x", "y", "z",
}
_CONFIG_PATH_RE = re.compile(
    r"\b([a-z0-9-]{3,24})\s+(?:service|daemon)\s+"
    r"(?:reads|uses|is configured in|configuration|configuration file|"
    r"is defined in|stores its|is stored in)\s+(/[/A-Za-z0-9_.-]{3,80})",
    re.IGNORECASE,
)
PACKAGE_PROVIDES_SERVICE = {
    "openssh-server": "sshd",
    "openssh": "ssh",
    "openssh-clients": "ssh",
    "httpd": "httpd",
    "nginx": "nginx",
    "mariadb-server": "mariadb",
    "mysql-server": "mysqld",
    "postgresql-server": "postgresql",
    "redis-server": "redis",
    "samba": "smb",
    "nfs-utils": "nfs-server",
    "firewalld": "firewalld",
    "vsftpd": "vsftpd",
    "dhcp-server": "dhcpd",
    "bind": "named",
    "chrony": "chronyd",
    "networkmanager": "networkmanager",
    "rsyslog": "rsyslog",
    "cronie": "crond",
    "at": "atd",
    "audit": "auditd",
    "docker": "docker",
    "sestools": "gaussdb",
}
_VERB_CMD_RE = re.compile(
    r"\b(start|stop|restart|reload|enable|disable|status|mask|unmask)\s+([a-z0-9@._-]+)"
)
_INSTALL_RE = re.compile(
    r"\b(?:install|instala(?:r|ndo|ção)?|remove|remov(?:er|e)|instalar)\s+([a-z0-9@._+-]{3,40})"
)

_INLINE_CMD_RE = re.compile(
    r"\b(systemctl|journalctl|dnf|yum|apt|firewall-cmd|nmcli|crontab|useradd|"
    r"groupadd|mount|fdisk|mkfs|openssl|sestatus|gsql|gs_ctl|smbclient|nginx|"
    r"httpd|ip|ss|ps|kill|tar|chmod|chown|ssh)\b[^\n]{0,24}?"
    r"\b(start|stop|restart|reload|enable|disable|status|install|remove|erase|"
    r"show|list|create|delete|add|mask)\s+([a-z0-9@._+-]{3,40})"
)


def entity_id(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", name.strip().lower()).strip("_")


class _InlinePatternsMixin:
    def _ingest_inline_patterns(self, text: str, doc_id: str, page: int) -> int:
        before = len(self.edges)
        for match in _CONFIG_PATH_RE.finditer(text):
            service, path = match.groups()
            if service not in _SERVICE_NAMES:
                continue
            path = path.rstrip(".,;:")
            service_id = self.add_entity(service, "service", doc_id, page)
            path_id = self.add_entity(path, "path", doc_id, page)
            self.add_relation(
                service_id, "configures", path_id,
                evidence=match.group(0)[:200],
                doc_id=doc_id, page=page,
            )
        for match in _INLINE_CMD_RE.finditer(text):
            command, verb, target = match.groups()
            if command not in COMMAND_WHITELIST:
                continue
            target = target.rstrip(".,;:")
            if entity_id(target) in _PLACEHOLDER_NAMES:
                continue
            command_id = self.add_entity(command, "command", doc_id, page)
            target_id = entity_id(target)
            if target.endswith((".service", ".socket", ".timer", ".target")):
                name = target.rsplit(".", 1)[0]
                if name in _PLACEHOLDER_NAMES:
                    continue
                unit_id = self.add_entity(name, "service", doc_id, page)
                self.add_relation(
                    command_id, "manages", unit_id,
                    evidence=match.group(0)[:200],
                    doc_id=doc_id, page=page,
                )
                continue
            if target.startswith("/"):
                path_id = self.add_entity(target, "path", doc_id, page)
                self.add_relation(
                    command_id, "located_in", path_id,
                    evidence=match.group(0)[:200],
                    doc_id=doc_id, page=page,
                )
                continue
            if verb in ("start", "stop", "restart", "reload", "enable",
                        "disable", "mask", "status") and target in _SERVICE_NAMES:
                unit_id = self.add_entity(target, "service", doc_id, page)
                self.add_relation(
                    command_id, "manages", unit_id,
                    evidence=match.group(0)[:200],
                    doc_id=doc_id, page=page,
                )
                continue
            if verb in ("install", "remove", "erase"):
                pkg_id = self.add_entity(target, "package", doc_id, page)
                self.add_relation(
                    command_id, "installs", pkg_id,
                    evidence=match.group(0)[:200],
                    doc_id=doc_id, page=page,
                )
                service = PACKAGE_PROVIDES_SERVICE.get(target)
                if service:
                    service_id = self.add_entity(service, "service", doc_id, page)
                    self.add_relation(
                        pkg_id, "belongs_to", service_id,
                        evidence=f"{target} fornece {service}",
                        doc_id=doc_id, page=page,
                    )
        return len(self.edges) - before


class KnowledgeGraph(_InlinePatternsMixin):
    def __init__(self, path: Optional[Path] = None, client: Optional[OllamaClient] = None):
        self.path = Path(path) if path else None
        self.client = client
        self.nodes: Dict[str, Dict[str, Any]] = {}
        self.edges: List[Dict[str, Any]] = []
        self.meta: Dict[str, Any] = {}
        self._index: Dict[str, str] = {}
        if path and Path(path).exists():
            self.load()

    def load(self) -> bool:
        if not self.path or not Path(self.path).exists():
            return False
        try:
            with open(self.path, encoding="utf-8") as handle:
                data = json.load(handle)
            self.nodes = data.get("nodes", {})
            self.edges = data.get("edges", [])
            self.meta = data.get("meta", {})
            self._reindex()
            return True
        except (OSError, ValueError) as error:
            print(f"[kag] grafo inválido ({error})")
            return False

    def save(self) -> None:
        if not self.path:
            return
        self.path.parent.mkdir(parents=True, exist_ok=True)
        payload = {
            "meta": {
                "nodes": len(self.nodes),
                "edges": len(self.edges),
                "created": self.meta.get("created", time.strftime("%Y-%m-%dT%H:%M:%S")),
            },
            "nodes": self.nodes,
            "edges": self.edges,
        }
        with open(self.path, "w", encoding="utf-8") as handle:
            json.dump(payload, handle, ensure_ascii=False, indent=1)

    def _reindex(self) -> None:
        self._index = {}
        for node_id, node in self.nodes.items():
            names = [node.get("name", "")] + list(node.get("aliases", []))
            for name in names:
                key = entity_id(name)
                if key:
                    self._index.setdefault(key, node_id)

    def add_entity(
        self,
        name: str,
        entity_type: str,
        doc_id: str = "",
        page: int = 0,
        alias: Optional[str] = None,
    ) -> str:
        key = entity_id(name)
        if not key:
            return ""
        node_id = self._index.get(key)
        if node_id is None:
            node_id = key
            self.nodes[node_id] = {
                "name": name.strip(),
                "type": entity_type,
                "aliases": [],
                "docs": [doc_id] if doc_id else [],
                "mentions": 0,
            }
            self._index[key] = node_id
        node = self.nodes[node_id]
        node["mentions"] = node.get("mentions", 0) + 1
        if doc_id and doc_id not in node["docs"]:
            node["docs"].append(doc_id)
        if alias:
            alias_key = entity_id(alias)
            if alias_key and alias not in node["aliases"]:
                node["aliases"].append(alias)
                self._index.setdefault(alias_key, node_id)
        return node_id

    def add_relation(
        self,
        source: str,
        relation: str,
        target: str,
        evidence: str = "",
        doc_id: str = "",
        page: int = 0,
    ) -> None:
        relation = relation if relation in RELATIONS else "related_to"
        if not source or not target or source == target:
            return
        for edge in self.edges:
            if (
                edge["source"] == source
                and edge["relation"] == relation
                and edge["target"] == target
            ):
                if doc_id and doc_id not in edge.get("docs", []):
                    edge.setdefault("docs", []).append(doc_id)
                return
        self.edges.append(
            {
                "source": source,
                "relation": relation,
                "target": target,
                "evidence": evidence[:240],
                "doc_id": doc_id,
                "page": page,
                "docs": [doc_id] if doc_id else [],
            }
        )

    def ingest_document(
        self,
        doc: Document,
        use_llm: bool = False,
        max_llm_chunks: int = 400,
        progress: Optional[Any] = None,
    ) -> int:
        from .chunking import chunk_document

        chunks = chunk_document(doc)
        added = 0
        llm_used = 0
        for chunk in chunks:
            added += self._ingest_chunk_rules(chunk, doc)
            if use_llm and llm_used < max_llm_chunks and self.client:
                llm_used += 1
                added += self._ingest_chunk_llm(chunk, doc)
            if progress:
                progress(chunk)
        return added

    def ingest_chunks(
        self,
        chunks: Sequence[Chunk],
        docs: Dict[str, Document],
        use_llm: bool = False,
        max_llm_chunks: int = 400,
        llm_chunk_ids: Optional[Set[str]] = None,
    ) -> int:
        added = 0
        llm_used = 0
        for chunk in chunks:
            doc = docs.get(chunk.doc_id)
            added += self._ingest_chunk_rules(chunk, doc)
            selected = llm_chunk_ids is None or chunk.chunk_id in llm_chunk_ids
            if use_llm and selected and llm_used < max_llm_chunks and self.client:
                llm_used += 1
                added += self._ingest_chunk_llm(chunk, doc)
        return added

    def _ingest_chunk_rules(self, chunk: Chunk, doc: Optional[Document]) -> int:
        text = chunk.text
        doc_id = chunk.doc_id
        page = chunk.page_start
        before = len(self.edges)

        for match in _UNIT_RE.finditer(text):
            unit = match.group(1)
            name = unit.rsplit(".", 1)[0]
            service_id = self.add_entity(name, "service", doc_id, page)
            self.add_entity(unit, "service", doc_id, page, alias=name)

        for match in _PATH_RE.finditer(text):
            self.add_entity(match.group(1), "path", doc_id, page)

        for match in _PKG_RE.finditer(text):
            pkg = match.group(1)
            pkg_id = self.add_entity(pkg, "package", doc_id, page)
            base = pkg.split("-")[0]
            if base != pkg and base in COMMAND_WHITELIST:
                self.add_relation(
                    self.add_entity(base, "command", doc_id, page),
                    "depends_on",
                    pkg_id,
                    evidence=f"{pkg} fornece {base}",
                    doc_id=doc_id,
                    page=page,
                )
            service = PACKAGE_PROVIDES_SERVICE.get(pkg)
            if service:
                service_id = self.add_entity(service, "service", doc_id, page)
                self.add_relation(
                    pkg_id, "belongs_to", service_id,
                    evidence=f"{pkg} fornece o serviço {service}",
                    doc_id=doc_id, page=page,
                )

        self._ingest_inline_patterns(text, doc_id, page)

        for line in text.splitlines():
            cmd_match = _CMD_LINE_RE.match(line)
            if not cmd_match:
                continue
            command = cmd_match.group(1)
            if command not in COMMAND_WHITELIST:
                continue
            command_id = self.add_entity(command, "command", doc_id, page)
            rest = cmd_match.group(2)

            for service_match in _SERVICE_WORD_RE.finditer(rest):
                name = service_match.group(1)
                if name in COMMAND_WHITELIST or name not in _SERVICE_NAMES:
                    continue
                unit_id = self.add_entity(name, "service", doc_id, page)
                self.add_relation(
                    command_id, "manages", unit_id,
                    evidence=f"{command} … {name} service",
                    doc_id=doc_id, page=page,
                )

            for verb_match in _VERB_CMD_RE.finditer(rest):
                verb, unit = verb_match.groups()
                name = unit.rsplit(".", 1)[0] if "." in unit else unit
                if name in COMMAND_WHITELIST or name not in _SERVICE_NAMES:
                    continue
                unit_id = self.add_entity(name, "service", doc_id, page)
                self.add_relation(
                    command_id, "manages", unit_id,
                    evidence=f"{command} {verb} {unit}",
                    doc_id=doc_id, page=page,
                )
            for install_match in _INSTALL_RE.finditer(rest):
                pkg = install_match.group(1)
                if len(pkg) < 4 or pkg in COMMAND_WHITELIST:
                    continue
                pkg_id = self.add_entity(pkg, "package", doc_id, page)
                self.add_relation(
                    command_id, "installs", pkg_id,
                    evidence=f"{command} … {pkg}",
                    doc_id=doc_id, page=page,
                )
            for path_match in _PATH_RE.finditer(rest):
                path_id = self.add_entity(path_match.group(1), "path", doc_id, page)
                self.add_relation(
                    command_id, "located_in", path_id,
                    evidence=line.strip()[:200],
                    doc_id=doc_id, page=page,
                )

        self._ingest_inline_patterns(text, doc_id, page)

        for line in text.splitlines():
            cmd_match = _CMD_LINE_RE.match(line)
            if not cmd_match:
                continue
            command = cmd_match.group(1)
            if command not in COMMAND_WHITELIST:
                continue
            command_id = self.add_entity(command, "command", doc_id, page)
            rest = cmd_match.group(2)

            for service_match in _SERVICE_WORD_RE.finditer(rest):
                name = service_match.group(1)
                if name in COMMAND_WHITELIST or name not in _SERVICE_NAMES:
                    continue
                unit_id = self.add_entity(name, "service", doc_id, page)
                self.add_relation(
                    command_id, "manages", unit_id,
                    evidence=f"{command} … {name} service",
                    doc_id=doc_id, page=page,
                )

            for verb_match in _VERB_CMD_RE.finditer(rest):
                verb, unit = verb_match.groups()
                name = unit.rsplit(".", 1)[0] if "." in unit else unit
                if name in COMMAND_WHITELIST or name not in _SERVICE_NAMES:
                    continue
                unit_id = self.add_entity(name, "service", doc_id, page)
                self.add_relation(
                    command_id, "manages", unit_id,
                    evidence=f"{command} {verb} {unit}",
                    doc_id=doc_id, page=page,
                )
            for install_match in _INSTALL_RE.finditer(rest):
                pkg = install_match.group(1)
                if len(pkg) < 4 or pkg in COMMAND_WHITELIST:
                    continue
                pkg_id = self.add_entity(pkg, "package", doc_id, page)
                self.add_relation(
                    command_id, "installs", pkg_id,
                    evidence=f"{command} … {pkg}",
                    doc_id=doc_id, page=page,
                )
            for path_match in _PATH_RE.finditer(rest):
                path_id = self.add_entity(path_match.group(1), "path", doc_id, page)
                self.add_relation(
                    command_id, "located_in", path_id,
                    evidence=line.strip()[:200],
                    doc_id=doc_id, page=page,
                )

        return len(self.edges) - before

    _LLM_SYSTEM = (
        "You extract a knowledge graph from technical documentation. "
        "Answer ONLY with compact JSON: "
        '{"entities":[{"name":"...","type":"command|package|service|path|file|protocol|concept"}],'
        '"relations":[{"source":"...","relation":"manages|installs|belongs_to|depends_on|'
        'configures|defines|located_in|type_of|related_to","target":"..."}]}. '
        "Use exact names from the text. Never invent entities. No prose."
    )

    def _ingest_chunk_llm(self, chunk: Chunk, doc: Optional[Document]) -> int:
        if not self.client:
            return 0
        try:
            raw = self.client.generate(
                prompt=chunk.text[:3000],
                system=self._LLM_SYSTEM,
                temperature=0.0,
                max_tokens=400,
                num_ctx=4096,
                keep_alive="30m",
            )
        except OllamaUnavailable:
            return 0
        payload = _parse_json_loose(raw)
        if not payload:
            return 0
        before = len(self.edges)
        ids: Dict[str, str] = {}
        for entity in payload.get("entities", [])[:40]:
            name = str(entity.get("name", "")).strip()
            entity_type = str(entity.get("type", "concept"))
            if not name or len(name) > 60:
                continue
            if entity_type not in TYPE_LABELS:
                entity_type = "concept"
            ids[name.lower()] = self.add_entity(
                name, entity_type, chunk.doc_id, chunk.page_start
            )
        for relation in payload.get("relations", [])[:40]:
            source = str(relation.get("source", "")).lower()
            target = str(relation.get("target", "")).lower()
            rel = str(relation.get("relation", "related_to"))
            source_id = ids.get(source) or (entity_id(source) if source in self._index else "")
            target_id = ids.get(target) or (entity_id(target) if target in self._index else "")
            if source_id and target_id:
                self.add_relation(
                    source_id, rel, target_id,
                    evidence=chunk.text[:200],
                    doc_id=chunk.doc_id, page=chunk.page_start,
                )
        return len(self.edges) - before

    def find_entities(self, text: str) -> List[str]:
        found: Set[str] = set()
        haystack = text or ""
        lowered = haystack.lower()
        for token in re.findall(r"[A-Za-z0-9][A-Za-z0-9@._/-]{2,}", haystack):
            key = entity_id(token)
            if key in self._index:
                found.add(self._index[key])
        for key in sorted(self._index, key=len, reverse=True):
            if len(key) < 4:
                continue
            name = self.nodes[self._index[key]]["name"]
            if name.lower() in lowered:
                found.add(self._index[key])
        return sorted(found)

    def neighbors(self, node_id: str, hops: int = 2) -> Dict[str, List[dict]]:
        adjacency: Dict[str, List[dict]] = defaultdict(list)
        for edge in self.edges:
            adjacency[edge["source"]].append(edge)
            reverse = dict(edge)
            reverse["_reverse"] = True
            adjacency[edge["target"]].append(reverse)

        visited: Set[str] = {node_id}
        frontier = [node_id]
        collected: List[dict] = []
        for _ in range(max(1, hops)):
            next_frontier: List[str] = []
            for current in frontier:
                for edge in adjacency.get(current, []):
                    other = edge["target"] if edge["source"] == current else edge["source"]
                    if other in visited:
                        continue
                    visited.add(other)
                    next_frontier.append(other)
                    collected.append({**edge, "_other": other})
            frontier = next_frontier
            if not frontier:
                break
        return {"entities": collected}

    def facts_for(
        self,
        text: str,
        language: str = "en",
        max_hops: int = 2,
        max_facts: int = 12,
    ) -> List[str]:
        entities = self.find_entities(text)
        if not entities:
            return []
        seen: Set[str] = set()
        facts: List[str] = []
        for entity in entities:
            if len(facts) >= max_facts:
                break
            for edge in self.neighbors(entity, hops=max_hops)["entities"]:
                signature = (
                    edge["source"], edge["relation"], edge["target"]
                )
                if signature in seen:
                    continue
                seen.add(signature)
                source = self.nodes.get(edge["source"], {}).get("name", edge["source"])
                target = self.nodes.get(edge["target"], {}).get("name", edge["target"])
                label = RELATIONS.get(edge["relation"], RELATIONS["related_to"])
                label = label.get(language, label["en"])
                facts.append(f"{source} —{label}→ {target}")
                if len(facts) >= max_facts:
                    break
        return facts

    def related_concepts(self, text: str, limit: int = 8) -> List[str]:
        entities = self.find_entities(text)
        concepts: List[str] = []
        for entity in entities:
            node = self.nodes.get(entity)
            if not node:
                continue
            concepts.append(f"{node['name']} ({TYPE_LABELS.get(node['type'], TYPE_LABELS['concept'])['pt']})")
        return concepts[:limit]

    def stats(self) -> Dict[str, Any]:
        types: Dict[str, int] = defaultdict(int)
        for node in self.nodes.values():
            types[node.get("type", "?")] += 1
        return {
            "nodes": len(self.nodes),
            "edges": len(self.edges),
            "types": dict(sorted(types.items(), key=lambda kv: -kv[1])),
            "path": str(self.path) if self.path else None,
        }

def _parse_json_loose(text: str) -> Optional[dict]:
    if not text:
        return None
    start = text.find("{")
    end = text.rfind("}")
    if start < 0 or end <= start:
        return None
    try:
        return json.loads(text[start:end + 1])
    except json.JSONDecodeError:
        return None
