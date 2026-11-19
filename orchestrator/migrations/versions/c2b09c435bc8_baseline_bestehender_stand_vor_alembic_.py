"""baseline - bestehender Stand vor Alembic-Einfuehrung

Revision ID: c2b09c435bc8
Revises: 
Create Date: 2026-11-19 12:02:02.865490

"""
from typing import Sequence, Union

from alembic import op
import sqlalchemy as sa


# revision identifiers, used by Alembic.
revision: str = 'c2b09c435bc8'
down_revision: Union[str, None] = None
branch_labels: Union[str, Sequence[str], None] = None
depends_on: Union[str, Sequence[str], None] = None


def upgrade() -> None:
    pass


def downgrade() -> None:
    pass
