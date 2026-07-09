"""Data models for the packing list domain."""
from __future__ import annotations

from dataclasses import dataclass, field, asdict
from typing import Optional


@dataclass
class PackingItem:
    """A single row inside a package's item table."""
    no: str = ""
    code: str = ""
    description: str = ""
    specification: str = ""
    qty: str = ""
    unit: str = ""
    remarks: str = ""

    def is_empty(self) -> bool:
        return not any(
            (self.no, self.code, self.description, self.specification, self.qty, self.unit, self.remarks)
        )

    def to_dict(self) -> dict:
        return asdict(self)


@dataclass
class Package:
    """A single package/case within the packing list."""
    package_no: str = ""
    description: str = ""
    status: str = ""
    contract_no: str = ""
    project_no: str = ""
    manufacturing_no: str = ""
    elevator_model: str = ""
    items: list[PackingItem] = field(default_factory=list)
    remarks: str = ""

    def to_dict(self) -> dict:
        return {
            "package_no": self.package_no,
            "description": self.description,
            "status": self.status,
            "contract_no": self.contract_no,
            "project_no": self.project_no,
            "manufacturing_no": self.manufacturing_no,
            "elevator_model": self.elevator_model,
            "remarks": self.remarks,
            "items": [it.to_dict() for it in self.items],
            "item_count": len(self.items),
        }


@dataclass
class PackingDocument:
    """A complete packing list document."""
    contract_no: str = ""
    project_no: str = ""
    manufacturing_no: str = ""
    elevator_model: str = ""
    floors_stops_doors: Optional[str] = None
    car_inside_size: Optional[str] = None
    car_entrance_size: Optional[str] = None
    remarks: Optional[str] = None
    sheet_name: str = ""
    packages: list[Package] = field(default_factory=list)

    @property
    def package_count(self) -> int:
        return len(self.packages)

    @property
    def item_count(self) -> int:
        return sum(len(p.items) for p in self.packages)

    def to_dict(self) -> dict:
        return {
            "contract_no": self.contract_no,
            "project_no": self.project_no,
            "manufacturing_no": self.manufacturing_no,
            "elevator_model": self.elevator_model,
            "floors_stops_doors": self.floors_stops_doors,
            "car_inside_size": self.car_inside_size,
            "car_entrance_size": self.car_entrance_size,
            "remarks": self.remarks,
            "sheet_name": self.sheet_name,
            "package_count": self.package_count,
            "item_count": self.item_count,
        }
