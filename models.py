from sqlalchemy import Column, Integer, String, Boolean, Date, Numeric, Text, ForeignKey
from sqlalchemy.orm import declarative_base, relationship

Base = declarative_base()

class Hall(Base):
    __tablename__ = "halls"
    id = Column(Integer, primary_key=True, index=True)
    hall_number = Column(String(20), unique=True, nullable=False)
    title = Column(String(150), nullable=False)
    floor = Column(Integer, default=1, nullable=False)
    capacity = Column(Integer, nullable=False)
    is_open = Column(Boolean, default=True, nullable=False)
    exhibits = relationship("Exhibit", back_populates="hall", cascade="all, delete-orphan")
    passes = relationship("Pass", back_populates="hall", cascade="all, delete-orphan")

class Exhibit(Base):
    __tablename__ = "exhibits"
    id = Column(Integer, primary_key=True, index=True)
    inv_number = Column(String(40), unique=True, nullable=False)
    name = Column(String(200), nullable=False)
    author = Column(String(120), nullable=True)
    creation_year = Column(String(30), nullable=True)
    hall_id = Column(Integer, ForeignKey("halls.id"), nullable=False)
    description = Column(Text, nullable=True)
    hall = relationship("Hall", back_populates="exhibits")

class Pass(Base):
    __tablename__ = "passes"
    id = Column(Integer, primary_key=True, index=True)
    pass_code = Column(String(30), unique=True, nullable=False)
    visitor_name = Column(String(150), nullable=False)
    category = Column(String(50), nullable=False)
    hall_id = Column(Integer, ForeignKey("halls.id"), nullable=False)
    issue_date = Column(Date, nullable=False)
    valid_until = Column(Date, nullable=False)
    visits_left = Column(Integer, default=5, nullable=False)
    price = Column(Numeric(10, 2), nullable=False)
    hall = relationship("Hall", back_populates="passes")