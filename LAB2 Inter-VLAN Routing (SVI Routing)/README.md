# Inter-VLAN Routing avec switch de couche 3 (SVI)

## Description

Ce lab met en place deux VLAN (RH et IT) sur un switch d'accès (SW-L2).  
Le routage entre les VLAN est assuré par un **switch de couche 3** (SW-L3) avec des interfaces virtuelles **SVI**, sans routeur externe.  
Il complète le lab Router-on-a-Stick: le routage se fait ici dans le switch.

## Topologie

![Topologie du lab](images/SVI_L3_Switch.jpg)

| Équipement | Interface | Rôle |
|---|---|---|
| SW-L2 | Fa0/1, Fa0/2 | Ports d'accès VLAN 10 (PC0, PC4) |
| SW-L2 | Fa0/3, Fa0/4 | Ports d'accès VLAN 20 (PC5, PC1) |
| SW-L2 | Gig0/1 | Trunk vers SW-L3 |
| SW-L3 | Gig1/0/23 | Trunk vers SW-L2 |
| SW-L3 | VLAN 10, VLAN 20 | SVI servant de passerelles |

## Plan d'adressage

| VLAN | Nom | Réseau | Passerelle (SVI) | Machines |
|---|---|---|---|---|
| 10 | RH | 192.168.10.0/24 | 192.168.10.1 | PC0 : .100, PC4 : .101 |
| 20 | IT | 192.168.20.0/24 | 192.168.20.1 | PC5 : .100, PC1 : .101 |

## Objectifs

- Créer les mêmes VLAN sur SW-L2 et SW-L3.
- Configurer un trunk 802.1Q entre les deux switchs.
- Activer le routage sur un switch de couche 3 avec `ip routing`.
- Créer des SVI qui jouent le rôle de passerelles.
- Valider la communication entre VLAN.

## Configuration

Les fichiers complets se trouvent dans le dossier [configs](configs/): `SW-L2.txt` et `SW-L3.txt`.

## Vérification

| Test | Commande | Résultat attendu |
|---|---|---|
| VLAN et ports | `show vlan brief` (SW-L2) | Fa0/1-2 en VLAN 10, Fa0/3-4 en VLAN 20 |
| Trunk | `show interfaces trunk` (les deux switchs) | VLAN 10 et 20 autorisés |
| SVI | `show ip interface brief` (SW-L3) | Vlan10 et Vlan20 en up/up |
| Routage | `show ip route` (SW-L3) | Deux réseaux connectés (C) |
| Inter-VLAN | `ping 192.168.20.100` depuis PC0 | Réussi |

## Compétences acquises

- Différencier un switch de couche 2 et de couche 3.
- Configurer des SVI et activer `ip routing`.
- Comprendre qu'une SVI passe en up/up seulement si le VLAN existe et qu'un port actif l'utilise.
- Comparer le router-on-a-stick et le routage par SVI. Le second évite un lien unique vers un routeur et est plus performant.

## Dépannage courant

- **SVI en down** : vérifie que le VLAN existe sur SW-L3 et que le trunk est actif.
- **Ping inter-VLAN en échec** : vérifie `ip routing` et la passerelle des PC.
- **Trunk non établi** : vérifie le mode trunk des deux côtés et les VLAN autorisés.
