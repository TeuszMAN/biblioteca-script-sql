-- PASSO 1 - CRIANDO BANCO DE DADOS
CREATE DATABASE biblioteca;
USE biblioteca;

-- PASSO 2 - CRIANDO TABELAS

--  tabela autor
CREATE TABLE IF NOT EXISTS author(
    id INT AUTO_INCREMENT PRIMARY KEY,
    name VARCHAR(100) NOT NULL
)


-- tabela categoria
CREATE TABLE IF NOT EXISTS category(
    id INT AUTO_INCREMENT PRIMARY KEY,
    name VARCHAR(100)
)

-- tabela livro
CREATE TABLE IF NOT EXISTS book(
    id INT AUTO_INCREMENT PRIMARY KEY,
    title VARCHAR(300) NOT NULL,
    year_publication SMALLINT
    author_id INT NOT NULL,
    category_id INT NOT NULL,
    CONSTRAINT fk_book_author FOREIGN KEY (author_id)
        REFERENCES author(id) ON DELETE CASCADE,
    CONSTRAINT fk_book_category FOREIGN KEY (category_id)
        REFERENCES category(id) ON DELETE CASCADE 
)


-- tabela estudante
CREATE TABLE IF NOT EXISTS student(
    id INT AUTO_INCREMENT PRIMARY KET,
    name VARCHAR(100) NOT NULL,
    email VARCHAR(100) NOT NULL UNIQUE
)


-- tabela emprestimo
CREATE TABLE IF NOT EXISTS loan(
    id INT AUTO_INCREMENT PRIMARY KEY,
    book_id INT NOT NULL,
    student_id INT NOT NULL,
    date_withdrawal DATE NOT NULL,
    date_expected DATE NOT NULL,
    date_return DATE,
    CONSTRAINT fk_loan_book FOREIGN KEY (book_id)
        REFERENCES book(id) ON DELETE CASCADE,
    CONSTRAINT fk_loan_student FOREIGN KEY (student_id)
        REFERENCES student(id) ON DELETE CASCADE
)

