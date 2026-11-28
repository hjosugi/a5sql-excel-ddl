CREATE DATABASE a5ddl_case CHARACTER SET utf8mb4;
USE a5ddl_case;

CREATE TABLE owner (
    key1 int NOT NULL,
    key2 int NOT NULL,
    line_id int NULL,
    PRIMARY KEY (key2, key1)
) ENGINE=InnoDB;

CREATE TABLE line (
    id int NOT NULL AUTO_INCREMENT,
    key1 int NOT NULL,
    key2 int NOT NULL,
    amount decimal(8,2) NOT NULL DEFAULT 3.50,
    note varchar(64) CHARACTER SET utf8mb4 COLLATE utf8mb4_bin
        DEFAULT 'a,b' COMMENT 'A5 DDL 日本語',
    doubled decimal(9,2) GENERATED ALWAYS AS (amount * 2) STORED,
    PRIMARY KEY (id),
    UNIQUE KEY u_note (note(12)),
    KEY line_owner (key2, key1),
    CONSTRAINT line_fk FOREIGN KEY (key2, key1) REFERENCES owner(key2, key1)
        ON DELETE CASCADE ON UPDATE CASCADE,
    CONSTRAINT line_check CHECK (amount >= 0)
) ENGINE=InnoDB AUTO_INCREMENT=23 COMMENT='orders';

ALTER TABLE owner ADD CONSTRAINT owner_fk
    FOREIGN KEY (line_id) REFERENCES line(id) ON DELETE SET NULL;
