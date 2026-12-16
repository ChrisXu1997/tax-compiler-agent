"""Structured ledger rules proposed by the model for local validation."""
from decimal import Decimal
from typing import Literal

from pydantic import Field, field_validator, model_validator

from .schema import RuleModel


class Term(RuleModel):
    code: str = Field(strict=True, pattern=r'\S')
    side: Literal['debit', 'credit']
    weight: str | None = Field(strict=True, pattern=r'^-?[01](?:\.[0-9]{1,6})?$')

    @field_validator('weight')
    @classmethod
    def bounded_weight(cls, value: str | None) -> str | None:
        if value is not None and not 0 < Decimal(value).copy_abs() <= 1:
            raise ValueError('权重绝对值须大于零且不超过一。')
        return value


class Proposal(RuleModel):
    field: str = Field(strict=True, pattern=r'\S')
    terms: list[Term] = Field(max_length=8)
    explanation: str = Field(strict=True, min_length=1, max_length=240, pattern=r'\S')

    @model_validator(mode='after')
    def validate_terms(self) -> 'Proposal':
        if len({(term.code, term.side) for term in self.terms}) != len(self.terms):
            raise ValueError('同一科目的同一借贷方向不能重复。')
        unknown = sum(term.weight is None for term in self.terms)
        if unknown and (unknown != len(self.terms) or unknown > 2):
            raise ValueError('由本地求权重时仅允许一项或两项，所有权重均须为 null。')
        return self


class Proposals(RuleModel):
    proposals: list[Proposal] = Field(max_length=8)
