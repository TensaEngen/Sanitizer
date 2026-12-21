package com.nemsa.service;

import com.nemsa.model.User;
import com.nemsa.repository.UserRepository;
import org.springframework.security.core.authority.SimpleGrantedAuthority;
import org.springframework.security.coredetails.UserDetails;
import org.springframework.security.coredetails.UserDetailsService;
import org.springframework.security.core.AuthenticationException;
import org.springframework.stereotype.Service;

import java.util.Collections;

@Service
public class UserServiceImpl implements UserDetailsService {

    private final UserRepository userRepository;

    public UserServiceImpl(UserRepository userRepository) {
        this.userRepository = userRepository;
    }

    @Override
    public org.springframework.security.coredetails.UserDetails loadUserByEmail(String email) throws AuthenticationException {
        User user = userRepository.findByEmail(email)
                .orElseThrow(() -> new org.springframework.security.core.AuthenticationException("User not found") {});

        return new org.springframework.security.coredetails.User(
                user.getEmail(),
                user.getPassword(),
                Collections.singleton(new SimpleGrantedAuthority("ROLE_USER"))
        );
    }
}